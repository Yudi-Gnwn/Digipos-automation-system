# Digipos

### Praktikum Automation System
Aplikasi Point of Sale (POS) lokal berbasis Python Flask dan SQLite.

## Tech Stack
- **Backend:** Python, Flask, SQLite (`sqlite3` tanpa ORM), `openpyxl`
- **Frontend:** Jinja2, Bootstrap 5 (offline), Vanilla JS

## Fitur Utama
- **Dashboard:** ringkasan stok & penjualan, grafik pendapatan 7 hari, 5 produk terlaris.
- **Produk & Kategori:** CRUD lengkap, pencarian, pengurutan, filter stok rendah & rentang harga.
- **Kasir:** keranjang belanja, estimasi kembalian, checkout *atomic* (`commit`/`rollback`), snapshot harga historis.
- **Riwayat & Export Excel:** filter transaksi + export 3 sheet (Ringkasan, Detail, Rekap Penjualan Produk).
- **Backup Database:** buat & unduh snapshot konsisten via `sqlite3.Connection.backup()`.

## Struktur Projek
- `app.py` — route Flask, transaksi, export Excel, backup
- `database.py`, `schema.sql`, `init_db.py` — koneksi, skema 4 tabel, seed awal
- `templates/`, `static/` — tampilan antarmuka & script keranjang
- `tests/test_app.py` — 21 uji integrasi otomatis
- `screenshots/`, `testing/hasil_pengujian.txt` — bukti tampilan & hasil uji

## Cara Menjalankan

**macOS / Linux:**
```sh
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
python init_db.py && python app.py
```

**Windows (PowerShell):**
```powershell
python -m venv .venv; .venv\Scripts\Activate.ps1
pip install -r requirements.txt
python init_db.py; python app.py
```

Buka `http://127.0.0.1:5000`.

## Pengujian
```sh
python tests/test_app.py
```
Seluruh **21 pengujian** berjalan pada database sementara dan lulus/berhasil.
