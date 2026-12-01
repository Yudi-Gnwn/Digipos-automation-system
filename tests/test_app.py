import csv
import io
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from contextlib import closing
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app as web
import database
import init_db
from openpyxl import load_workbook
from unittest.mock import patch

class TestPOS(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        root = Path(self.tmp.name)
        for module, attr, value in [(database,'DATABASE_DIR',root),(database,'DATABASE_PATH',root/'test.db'),(init_db,'DATABASE_DIR',root),(init_db,'DATABASE_PATH',root/'test.db'),(web,'EXPORT_DIR',root/'exports'),(web,'BACKUP_DIR',root/'backups')]:
            p=patch.object(module,attr,value);p.start();self.addCleanup(p.stop)
        web.EXPORT_DIR.mkdir();web.BACKUP_DIR.mkdir()
        init_db.initialize_database()
        self.client=web.app.test_client()
    def sql(self, sql, params=()):
        with closing(database.get_db_connection()) as db, db:
            return db.execute(sql,params).fetchall()
    def state(self):
        return (self.sql('SELECT count(*) FROM transaksi')[0][0],self.sql('SELECT count(*) FROM detail_transaksi')[0][0], [tuple(r) for r in self.sql('SELECT id,stok FROM produk ORDER BY id')])
    def product(self,code='UJI001',name='Produk Uji',harga='9000',stok='12'):
        return dict(kode_produk=code,nama_produk=name,kategori_id='1',harga=harga,stok=stok)
    def checkout(self,items='1:2,2:1',pay=50000):
        return self.client.post('/kasir/checkout',data={'items':items,'jumlah_bayar':pay},follow_redirects=True)
    def test_01_database_baru(self):
        self.assertEqual(self.sql('PRAGMA integrity_check')[0][0],'ok');self.assertEqual(len(self.sql('SELECT * FROM produk')),15)
    def test_02_seed_berulang(self):
        init_db.initialize_database();self.assertEqual(len(self.sql('SELECT * FROM produk')),15);self.assertEqual(len(self.sql('SELECT * FROM kategori')),5)
    def test_03_crud(self):
        self.client.post('/produk/tambah',data=self.product());pid=self.sql('SELECT id FROM produk WHERE kode_produk=?',('UJI001',))[0][0]
        self.assertIn(b'Produk Uji',self.client.get('/produk?q=UJI001').data)
        self.client.post(f'/produk/edit/{pid}',data=self.product(name='Produk Revisi'));self.assertEqual(self.sql('SELECT nama_produk FROM produk WHERE id=?',(pid,))[0][0],'Produk Revisi')
        self.client.post(f'/produk/hapus/{pid}');self.assertFalse(self.sql('SELECT id FROM produk WHERE id=?',(pid,)))
    def test_04_duplikat(self):
        r=self.client.post('/produk/tambah',data=self.product(code='PRD001'));self.assertIn(b'Kode duplikat',r.data);self.assertEqual(len(self.sql('SELECT * FROM produk')),15)
    def test_05_filter(self):
        r=self.client.get('/produk?q=Kopi&harga_min=14000&harga_max=16000');self.assertIn(b'Kopi Susu',r.data);self.assertNotIn(b'Americano',r.data)
        r=self.client.get('/produk?harga_min=5000&harga_max=8000');self.assertIn(b'Air Mineral',r.data);self.assertNotIn(b'Kopi Susu',r.data)
        self.assertIn(b'Harga minimum tidak boleh', self.client.get('/produk?harga_min=8000&harga_max=5000',follow_redirects=True).data)
        self.assertIn(b'Keripik Kentang',self.client.get('/produk?stok_rendah=on').data)
    def test_06_mult_produk(self):
        r=self.checkout();self.assertIn(b'Transaksi berhasil',r.data);self.assertEqual(self.sql('SELECT total_harga FROM transaksi')[0][0],42000);self.assertEqual(len(self.sql('SELECT * FROM detail_transaksi')),2)
    def test_07_stok(self):
        before=self.state();self.checkout();self.assertEqual(self.sql('SELECT stok FROM produk WHERE id=1')[0][0],before[2][0][1]-2);self.assertEqual(self.sql('SELECT stok FROM produk WHERE id=2')[0][0],before[2][1][1]-1)
    def test_08_stok_kurang(self):
        before=self.state();self.assertIn(b'tidak mencukupi',self.checkout('1:999',99999999).data);self.assertEqual(before,self.state())
    def test_09_bayar_kurang(self):
        before=self.state();self.assertIn(b'pembayaran kurang',self.checkout(pay=1).data);self.assertEqual(before,self.state())
    def test_10_rollback(self):
        # Trigger hanya di DB sementara: gagal ketika detail kedua ditulis, setelah stok pertama berubah.
        self.sql("CREATE TRIGGER gagal_uji BEFORE INSERT ON detail_transaksi WHEN NEW.produk_id=2 BEGIN SELECT RAISE(ABORT,'Kegagalan uji rollback'); END")
        before=self.state();self.assertIn(b'Kegagalan uji rollback',self.checkout().data);self.assertEqual(before,self.state())
    def test_11_snapshot(self):
        self.checkout();self.client.post('/produk/edit/1',data=self.product(name='Kopi Baru',harga='20000'))
        self.assertEqual(tuple(self.sql('SELECT nama_produk,harga_satuan FROM detail_transaksi WHERE produk_id=1')[0]),('Kopi Susu',15000))
        self.assertIn(b'Kopi Susu',self.client.get('/transaksi/1').data)
    def test_12_excel(self):
        self.checkout();r=self.client.get('/transaksi/export');w=load_workbook(io.BytesIO(r.data));r.close();self.assertEqual(len(w.sheetnames),3)
        recap=list(w['Rekap Penjualan Produk'].values);self.assertEqual(recap[1],('PRD001','Kopi Susu',2,30000));self.assertEqual(sum(row[3] for row in recap[1:]),42000)
        r2=self.client.get('/transaksi/export?kode=tidak_ada');w2=load_workbook(io.BytesIO(r2.data));r2.close();self.assertEqual(w2['Rekap Penjualan Produk'].max_row,1)
    def test_13_backup(self):
        self.checkout();self.client.post('/backup/create');f=next(web.BACKUP_DIR.glob('*.db'));r=self.client.get('/backup/download/'+f.name);self.assertEqual(r.data,f.read_bytes());r.close()
        with closing(sqlite3.connect(f)) as db:self.assertEqual(db.execute('PRAGMA integrity_check').fetchone()[0],'ok');self.assertEqual(db.execute('SELECT count(*) FROM transaksi').fetchone()[0],1)
    def test_14_menu(self):
        for url in ['/','/kasir','/produk','/kategori','/transaksi','/backup','/produk/tambah','/produk/edit/1']:
            self.assertEqual(self.client.get(url).status_code,200,url)
    def test_15_dashboard(self):
        self.checkout();r=self.client.get('/');self.assertIn(b'5 produk terlaris',r.data);self.assertIn(b'2 unit',r.data);self.assertIn(b'Rp42.000',r.data);self.assertEqual(r.data.count(b'class="bar-fill"'),7)
    def test_16_validasi_qty(self):
        before=self.state();self.assertIn(b'Jumlah pembelian tidak valid',self.checkout('1:3,1:-1').data);self.assertEqual(before,self.state())

    def test_17_injeksi_sql(self):
        before=self.state(); r=self.client.get('/produk',query_string={'q':"' OR 1=1 --",'sort':'p.harga; DROP TABLE produk'})
        self.assertEqual(r.status_code,200); self.assertNotIn(b'Kopi Susu',r.data); self.assertEqual(before,self.state())
    def test_18_validasi_angka(self):
        for val in ['-1','1.5','abc','9999999999999999999999999']:
            r=self.client.post('/produk/tambah',data=self.product(harga=val)); self.assertIn(b'Harga harus',r.data)
        self.assertEqual(len(self.sql('SELECT * FROM produk')),15)
        self.assertEqual(self.client.get('/produk?harga_min=99999999999999999999999',follow_redirects=True).status_code,200)
    def test_19_duplikat_item_dan_produk_tidak_ada(self):
        before=self.state(); self.assertIn(b'Produk tidak tersedia',self.checkout('1:1,999:1').data); self.assertEqual(before,self.state())
        self.checkout('1:1,1:2'); self.assertEqual(self.sql('SELECT jumlah FROM detail_transaksi')[0][0],3); self.assertEqual(self.sql('SELECT stok FROM produk WHERE id=1')[0][0],before[2][0][1]-3)
    def test_20_excel_filter_tanggal(self):
        self.checkout(); self.sql("UPDATE transaksi SET tanggal_transaksi=?",('2026-01-01 12:00:00',)); self.checkout('3:1')
        r=self.client.get('/transaksi/export?mulai=2026-01-01&sampai=2026-01-01'); w=load_workbook(io.BytesIO(r.data));r.close()
        self.assertEqual(sum(x[3] for x in list(w['Rekap Penjualan Produk'].values)[1:]),42000)
        self.assertEqual(w['Detail Penjualan'].max_row,3)
    def test_21_kategori_dan_referensi(self):
        self.client.post('/kategori/tambah',data={'nama_kategori':'Kategori Uji'}); k=self.sql('SELECT id FROM kategori WHERE nama_kategori=?',('Kategori Uji',))[0][0]
        self.client.post(f'/kategori/edit/{k}',data={'nama_kategori':'Kategori Revisi'});self.assertEqual(self.sql('SELECT nama_kategori FROM kategori WHERE id=?',(k,))[0][0],'Kategori Revisi')
        self.client.post(f'/kategori/hapus/{k}');self.assertFalse(self.sql('SELECT id FROM kategori WHERE id=?',(k,)))
        self.assertIn(b'masih digunakan',self.client.post('/kategori/hapus/1',follow_redirects=True).data)
        self.checkout(); self.assertIn(b'memiliki riwayat',self.client.post('/produk/hapus/1',follow_redirects=True).data)

if __name__=='__main__': unittest.main(verbosity=2)
