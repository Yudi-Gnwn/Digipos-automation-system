import os
import re
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
from contextlib import closing
from flask import Flask, flash, redirect, render_template, request, send_from_directory, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from database import get_db_connection, DATABASE_PATH, BASE_DIR

app = Flask(__name__)
app.secret_key = os.environ.get("DIGIPOS_SECRET_KEY") or os.urandom(32)
EXPORT_DIR = BASE_DIR / "exports"
BACKUP_DIR = BASE_DIR / "backups"
EXPORT_DIR.mkdir(exist_ok=True)
BACKUP_DIR.mkdir(exist_ok=True)


def rupiah(value):
    return f"Rp{int(value or 0):,}".replace(",", ".")


app.jinja_env.filters["rupiah"] = rupiah


def read_int(form, field, label, minimum=0):
    try:
        value = int(form.get(field, ""))
        if value < minimum or value > 9223372036854775807:
            raise ValueError
        return value
    except (TypeError, ValueError):
        raise ValueError(f"{label} harus berupa angka minimal {minimum}.")


@app.route("/")
def dashboard():
    db = get_db_connection()
    # MATERI 4: SELECT data; MATERI 8: ORDER BY dan LIMIT
    stats = db.execute("SELECT COUNT(*) AS total_produk, COALESCE(SUM(stok), 0) AS total_stok FROM produk").fetchone()
    today = datetime.now().strftime("%Y-%m-%d")
    today_stats = db.execute("SELECT COUNT(*) AS jumlah, COALESCE(SUM(total_harga), 0) AS pendapatan FROM transaksi WHERE date(tanggal_transaksi) = ?", (today,)).fetchone()
    low_stock = db.execute("SELECT p.*, k.nama_kategori FROM produk p INNER JOIN kategori k ON k.id = p.kategori_id WHERE p.stok <= 5 ORDER BY p.stok, p.nama_produk").fetchall()
    latest = db.execute("SELECT * FROM transaksi ORDER BY tanggal_transaksi DESC, id DESC LIMIT 5").fetchall()
    # Jumlah unit terjual per produk (ID stabil meskipun nama berubah).
    best = db.execute("""SELECT p.id, p.nama_produk, SUM(d.jumlah) AS unit,
        SUM(d.subtotal) AS pendapatan FROM detail_transaksi d
        INNER JOIN produk p ON p.id = d.produk_id
        GROUP BY p.id, p.nama_produk ORDER BY unit DESC, p.id ASC LIMIT 5""").fetchall()
    # Pendapatan 7 hari kalender, termasuk hari tanpa transaksi.
    start = (datetime.now().date() - timedelta(days=6)).isoformat()
    rows = db.execute("""SELECT date(tanggal_transaksi) AS hari, SUM(total_harga) AS total
        FROM transaksi WHERE date(tanggal_transaksi) BETWEEN ? AND ?
        GROUP BY date(tanggal_transaksi) ORDER BY hari""", (start, today)).fetchall()
    totals = {r["hari"]: r["total"] for r in rows}
    days = [(datetime.now().date() - timedelta(days=i)).isoformat() for i in range(6, -1, -1)]
    revenue = [{"hari": d, "total": totals.get(d, 0)} for d in days]
    db.close()
    return render_template("dashboard.html", stats=stats, today_stats=today_stats,
        low_stock=low_stock, latest=latest, best=best, revenue=revenue,
        max_revenue=max(1, max(r["total"] for r in revenue)),
        max_units=max([r["unit"] for r in best] or [1]))


@app.route("/kategori")
def kategori():
    db = get_db_connection()
    rows = db.execute("SELECT k.*, COUNT(p.id) AS jumlah_produk FROM kategori k LEFT JOIN produk p ON p.kategori_id = k.id GROUP BY k.id ORDER BY k.nama_kategori").fetchall()
    db.close()
    return render_template("kategori.html", categories=rows)


@app.post("/kategori/tambah")
def kategori_tambah():
    name = request.form.get("nama_kategori", "").strip()
    if not name:
        flash("Nama kategori wajib diisi.", "danger")
    else:
        db = get_db_connection()
        try:
            db.execute("INSERT INTO kategori (nama_kategori) VALUES (?)", (name,)); db.commit(); flash("Kategori berhasil ditambahkan.", "success")
        except sqlite3.IntegrityError: flash("Nama kategori sudah digunakan.", "danger")
        finally: db.close()
    return redirect(url_for("kategori"))


@app.post("/kategori/edit/<int:category_id>")
def kategori_edit(category_id):
    name = request.form.get("nama_kategori", "").strip()
    if not name:
        flash("Nama kategori wajib diisi.", "danger")
        return redirect(url_for("kategori"))
    db = get_db_connection()
    try:
        db.execute("UPDATE kategori SET nama_kategori = ? WHERE id = ?", (name, category_id)); db.commit(); flash("Kategori berhasil diubah.", "success")
    except sqlite3.IntegrityError: flash("Nama kategori kosong atau sudah digunakan.", "danger")
    finally: db.close()
    return redirect(url_for("kategori"))


@app.post("/kategori/hapus/<int:category_id>")
def kategori_hapus(category_id):
    db = get_db_connection()
    used = db.execute("SELECT COUNT(*) AS jumlah FROM produk WHERE kategori_id = ?", (category_id,)).fetchone()["jumlah"]
    if used:
        flash("Kategori tidak dapat dihapus karena masih digunakan produk.", "danger")
    else:
        db.execute("DELETE FROM kategori WHERE id = ?", (category_id,)); db.commit(); flash("Kategori berhasil dihapus.", "success")
    db.close(); return redirect(url_for("kategori"))


def product_form(product=None):
    db = get_db_connection(); categories = db.execute("SELECT * FROM kategori ORDER BY nama_kategori").fetchall(); db.close()
    return render_template("produk_form.html", product=product, categories=categories)


@app.route("/produk")
def produk():
    keyword = request.args.get("q", "").strip(); category = request.args.get("kategori", ""); low = request.args.get("stok_rendah", ""); sort = request.args.get("sort", "nama")
    allowed = {"nama": "p.nama_produk ASC", "harga_asc": "p.harga ASC", "harga_desc": "p.harga DESC", "stok": "p.stok ASC"}
    clauses, params = [], []
    if keyword: clauses.append("(p.kode_produk LIKE ? OR p.nama_produk LIKE ?)"); params += [f"%{keyword}%", f"%{keyword}%"]
    if category.isascii() and category.isdigit() and len(category) <= 18: clauses.append("p.kategori_id = ?"); params.append(int(category))
    if low: clauses.append("p.stok <= 5")
    harga_min = request.args.get("harga_min", "").strip()
    harga_max = request.args.get("harga_max", "").strip()
    try:
        minimum = read_int(request.args, "harga_min", "Harga minimum") if harga_min else None
        maximum = read_int(request.args, "harga_max", "Harga maksimum") if harga_max else None
        if minimum is not None and maximum is not None and minimum > maximum:
            raise ValueError("Harga minimum tidak boleh melebihi harga maksimum.")
        # Nilai input dipasang melalui placeholder, bukan interpolasi SQL.
        if minimum is not None: clauses.append("p.harga >= ?"); params.append(minimum)
        if maximum is not None: clauses.append("p.harga <= ?"); params.append(maximum)
    except ValueError as error:
        flash(str(error), "danger")
        return redirect(url_for("produk"))
    sql = "SELECT p.*, k.nama_kategori FROM produk p INNER JOIN kategori k ON p.kategori_id = k.id"
    if clauses: sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY " + allowed.get(sort, allowed["nama"])
    db = get_db_connection(); products = db.execute(sql, params).fetchall(); categories = db.execute("SELECT * FROM kategori ORDER BY nama_kategori").fetchall(); db.close()
    return render_template("produk.html", products=products, categories=categories, q=keyword, selected_category=category, low=low, sort=sort, harga_min=harga_min, harga_max=harga_max)


@app.route("/produk/tambah", methods=["GET", "POST"])
def produk_tambah():
    if request.method == "GET": return product_form()
    try:
        code, name = request.form.get("kode_produk", "").strip(), request.form.get("nama_produk", "").strip()
        category = read_int(request.form, "kategori_id", "Kategori", 1); price = read_int(request.form, "harga", "Harga"); stock = read_int(request.form, "stok", "Stok")
        if not code or not name: raise ValueError("Kode dan nama produk wajib diisi.")
        with closing(get_db_connection()) as db, db:
            db.execute("INSERT INTO produk (kode_produk, nama_produk, kategori_id, harga, stok) VALUES (?, ?, ?, ?, ?)", (code, name, category, price, stock))
        flash("Produk berhasil ditambahkan.", "success"); return redirect(url_for("produk"))
    except (ValueError, sqlite3.IntegrityError) as error: flash("Gagal menambah produk: " + ("Kode duplikat atau kategori tidak valid." if isinstance(error, sqlite3.IntegrityError) else str(error)), "danger"); return product_form()


@app.route("/produk/edit/<int:product_id>", methods=["GET", "POST"])
def produk_edit(product_id):
    db = get_db_connection(); product = db.execute("SELECT * FROM produk WHERE id = ?", (product_id,)).fetchone(); db.close()
    if not product: flash("Produk tidak ditemukan.", "danger"); return redirect(url_for("produk"))
    if request.method == "GET": return product_form(product)
    try:
        name = request.form.get("nama_produk", "").strip(); category = read_int(request.form, "kategori_id", "Kategori", 1); price = read_int(request.form, "harga", "Harga"); stock = read_int(request.form, "stok", "Stok")
        if not name: raise ValueError("Nama produk wajib diisi.")
        with closing(get_db_connection()) as db, db:
            db.execute("UPDATE produk SET nama_produk = ?, kategori_id = ?, harga = ?, stok = ? WHERE id = ?", (name, category, price, stock, product_id))
        flash("Produk berhasil diubah.", "success"); return redirect(url_for("produk"))
    except (ValueError, sqlite3.IntegrityError) as error: flash("Gagal mengubah produk: " + str(error), "danger"); return product_form(product)


@app.post("/produk/hapus/<int:product_id>")
def produk_hapus(product_id):
    db = get_db_connection()
    try: db.execute("DELETE FROM produk WHERE id = ?", (product_id,)); db.commit(); flash("Produk berhasil dihapus.", "success")
    except sqlite3.IntegrityError: flash("Produk tidak dapat dihapus karena memiliki riwayat transaksi.", "danger")
    finally: db.close()
    return redirect(url_for("produk"))


@app.route("/kasir")
def kasir():
    db = get_db_connection(); products = db.execute("SELECT * FROM produk WHERE stok > 0 ORDER BY nama_produk").fetchall(); db.close(); return render_template("kasir.html", products=products)


@app.post("/kasir/checkout")
def checkout():
    try:
        items = request.form.get("items", "")
        payment = read_int(request.form, "jumlah_bayar", "Jumlah bayar")
        requested = {}
        for part in items.split(","):
            if part:
                pid, qty = map(int, part.split(":"))
                if pid <= 0 or qty <= 0: raise ValueError("Jumlah pembelian tidak valid.")
                requested[pid] = requested.get(pid, 0) + qty
        if not requested: raise ValueError("Keranjang masih kosong.")
        if any(qty <= 0 for qty in requested.values()): raise ValueError("Jumlah pembelian tidak valid.")
        db = get_db_connection(); db.execute("BEGIN IMMEDIATE")
        verified = []
        for pid, qty in requested.items():
            product = db.execute("SELECT * FROM produk WHERE id = ?", (pid,)).fetchone()
            if not product: raise ValueError("Produk tidak tersedia.")
            if product["stok"] < qty: raise ValueError(f"Stok {product['nama_produk']} tidak mencukupi.")
            verified.append((product, qty))
        total = sum(product["harga"] * qty for product, qty in verified)
        if payment < total: raise ValueError("Uang pembayaran kurang dari total transaksi.")
        code = "TRX-" + datetime.now().strftime("%Y%m%d%H%M%S%f")
        cursor = db.execute("INSERT INTO transaksi (kode_transaksi, tanggal_transaksi, total_harga, jumlah_bayar, kembalian) VALUES (?, ?, ?, ?, ?)", (code, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), total, payment, payment - total))
        transaction_id = cursor.lastrowid
        for product, qty in verified:
            db.execute("INSERT INTO detail_transaksi (transaksi_id, produk_id, nama_produk, harga_satuan, jumlah, subtotal) VALUES (?, ?, ?, ?, ?, ?)", (transaction_id, product["id"], product["nama_produk"], product["harga"], qty, product["harga"] * qty))
            updated = db.execute("UPDATE produk SET stok = stok - ? WHERE id = ? AND stok >= ?", (qty, product["id"], qty))
            if updated.rowcount != 1: raise ValueError("Stok berubah dan tidak mencukupi.")
        # MATERI 11: COMMIT dan ROLLBACK — atomicity: semua berhasil atau semua dibatalkan.
        db.commit(); db.close(); flash("Transaksi berhasil disimpan.", "success"); return redirect(url_for("transaksi_detail", transaction_id=transaction_id))
    except Exception as error:
        if "db" in locals(): db.rollback(); db.close()
        flash("Transaksi gagal: " + str(error), "danger"); return redirect(url_for("kasir"))


def transaction_filters():
    code = request.args.get("kode", "").strip(); start = request.args.get("mulai", ""); end = request.args.get("sampai", "")
    clauses, params = [], []
    if code: clauses.append("kode_transaksi LIKE ?"); params.append(f"%{code}%")
    if start: clauses.append("date(tanggal_transaksi) >= ?"); params.append(start)
    if end: clauses.append("date(tanggal_transaksi) <= ?"); params.append(end)
    return code, start, end, clauses, params


@app.route("/transaksi")
def transaksi():
    code, start, end, clauses, params = transaction_filters(); sql = "SELECT * FROM transaksi" + ((" WHERE " + " AND ".join(clauses)) if clauses else "") + " ORDER BY tanggal_transaksi DESC, id DESC"
    db = get_db_connection(); rows = db.execute(sql, params).fetchall(); db.close(); return render_template("transaksi.html", transactions=rows, code=code, start=start, end=end)


@app.route("/transaksi/<int:transaction_id>")
def transaksi_detail(transaction_id):
    db = get_db_connection(); transaction = db.execute("SELECT * FROM transaksi WHERE id = ?", (transaction_id,)).fetchone(); details = db.execute("SELECT d.*, p.kode_produk FROM detail_transaksi d INNER JOIN produk p ON p.id = d.produk_id WHERE d.transaksi_id = ?", (transaction_id,)).fetchall(); db.close()
    if not transaction: flash("Transaksi tidak ditemukan.", "danger"); return redirect(url_for("transaksi"))
    return render_template("transaksi_detail.html", transaction=transaction, details=details)


def make_excel(rows, details, recap):
    workbook = Workbook(); summary = workbook.active; summary.title = "Ringkasan Transaksi"; detail_sheet = workbook.create_sheet("Detail Penjualan")
    headers = ["Nomor", "Kode transaksi", "Tanggal", "Total harga", "Jumlah bayar", "Kembalian"]
    summary.append(headers)
    for number, row in enumerate(rows, 1): summary.append([number, row["kode_transaksi"], row["tanggal_transaksi"], row["total_harga"], row["jumlah_bayar"], row["kembalian"]])
    detail_sheet.append(["Kode transaksi", "Tanggal", "Nama produk", "Harga satuan", "Jumlah", "Subtotal"])
    for row in details: detail_sheet.append(list(row))
    recap_sheet = workbook.create_sheet("Rekap Penjualan Produk")
    recap_sheet.append(["Kode produk", "Nama produk saat ini", "Unit terjual", "Pendapatan"])
    for row in recap: recap_sheet.append(list(row))
    # Cegah teks input pengguna dianggap formula Excel (mis. nama =1+1).
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                if cell.data_type == "f": cell.data_type = "s"
    for row in recap_sheet.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = '"Rp"#,##0'
    header_fill = PatternFill("solid", fgColor="193E68"); thin = Side(style="thin", color="B7C4D3")
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"; sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]: cell.font = Font(bold=True, color="FFFFFF"); cell.fill = header_fill; cell.border = Border(bottom=thin)
        for column in sheet.columns: sheet.column_dimensions[get_column_letter(column[0].column)].width = min(max(max(len(str(c.value or "")) for c in column) + 2, 12), 28)
        for row in sheet.iter_rows(min_row=2):
            for cell in row: cell.border = Border(bottom=thin)
    for row in summary.iter_rows(min_row=2, min_col=4, max_col=6):
        for cell in row: cell.number_format = '"Rp"#,##0'
    for row in detail_sheet.iter_rows(min_row=2, min_col=4, max_col=4): row[0].number_format = '"Rp"#,##0'
    for row in detail_sheet.iter_rows(min_row=2, min_col=6, max_col=6): row[0].number_format = '"Rp"#,##0'
    total_row = summary.max_row + 2; summary.cell(total_row, 3, "Total pendapatan"); summary.cell(total_row, 4, f"=SUM(D2:D{summary.max_row})" if rows else 0); summary.cell(total_row, 4).number_format = '"Rp"#,##0'
    filename = "laporan_penjualan_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx"; path = EXPORT_DIR / filename; workbook.save(path); return filename


@app.route("/transaksi/export")
def export_excel():
    code, start, end, clauses, params = transaction_filters(); sql = "SELECT * FROM transaksi" + ((" WHERE " + " AND ".join(clauses)) if clauses else "") + " ORDER BY tanggal_transaksi DESC"; db = get_db_connection(); rows = db.execute(sql, params).fetchall(); ids = [row["id"] for row in rows]
    details, recap = [], []
    if ids:
        placeholders = ",".join("?" * len(ids)); details = db.execute(f"SELECT t.kode_transaksi, t.tanggal_transaksi, d.nama_produk, d.harga_satuan, d.jumlah, d.subtotal FROM detail_transaksi d INNER JOIN transaksi t ON t.id = d.transaksi_id WHERE t.id IN ({placeholders}) ORDER BY t.tanggal_transaksi DESC", ids).fetchall()
        # Rekap mengikuti filter transaksi yang sama dengan dua worksheet awal.
        recap = db.execute(f"""SELECT p.kode_produk, p.nama_produk, SUM(d.jumlah), SUM(d.subtotal)
            FROM detail_transaksi d INNER JOIN produk p ON p.id = d.produk_id
            WHERE d.transaksi_id IN ({placeholders}) GROUP BY p.id, p.kode_produk, p.nama_produk
            ORDER BY SUM(d.jumlah) DESC, p.id ASC""", ids).fetchall()
    db.close(); filename = make_excel(rows, details, recap); return send_from_directory(EXPORT_DIR, filename, as_attachment=True)


@app.route("/backup")
def backup():
    files = sorted([p for p in BACKUP_DIR.iterdir() if p.is_file() and p.suffix == ".db"], key=lambda p: p.stat().st_mtime, reverse=True); return render_template("backup.html", files=files)


@app.post("/backup/create")
def backup_create():
    filename = "digipos_backup_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".db"; target = BACKUP_DIR / filename
    source = get_db_connection(); destination = sqlite3.connect(target)
    try: source.backup(destination); flash("Backup berhasil dibuat.", "success")
    finally: destination.close(); source.close()
    return redirect(url_for("backup"))


@app.get("/backup/download/<path:filename>")
def backup_download(filename):
    if Path(filename).name != filename or not filename.endswith(".db"): return "Nama file tidak valid", 400
    return send_from_directory(BACKUP_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=False, host="127.0.0.1", port=5000)
