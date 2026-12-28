import csv
import io
import os
import re
import socket
import sqlite3
from datetime import date, datetime
from functools import wraps

from flask import (
    Flask,
    Response,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash

from database import (
    DAFTAR_BARIS,
    DAFTAR_GEDUNG,
    DAFTAR_LORONG,
    DAFTAR_TINGKAT,
    DB_PATH,
    DEFAULT_ISI_PALET_STANDAR,
    DEFAULT_ISI_PALET_SUPERPANEL,
    KAPASITAS_SLOT_LORONG,
    format_lokasi_lengkap,
    get_db_connection,
    init_db,
    klasifikasi_okupansi,
    proses_barang_keluar_fifo,
)

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "grc-warehouse-fifo-secret-2026")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"

# Pastikan database dan tabel langsung diinisialisasi saat modul dimuat
init_db()


@app.before_request
def load_logged_in_user():
    """Muat data pengguna aktif dari DB pada setiap request agar status role/aktif selalu sinkron."""
    user_id = session.get("user_id")
    if user_id is None:
        g.current_user = None
        return

    conn = get_db_connection()
    try:
        user = conn.execute(
            "SELECT id, username, nama_lengkap, role, is_active FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
    finally:
        conn.close()

    if user is None or not user["is_active"]:
        session.clear()
        g.current_user = None
    else:
        g.current_user = dict(user)


def login_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        return view_func(*args, **kwargs)

    return wrapped


VALID_ROLES = {
    "admin": "Admin",
    "operator_masuk": "Operator 1 (Barang Masuk)",
    "operator_keluar": "Operator 2 (Barang Keluar)",
}


def admin_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        if g.current_user["role"] != "admin":
            flash("Akses ditolak. Fitur ini hanya dapat diakses oleh Admin.", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapped


def masuk_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        if g.current_user["role"] not in ("admin", "operator_masuk"):
            flash("Akses ditolak. Akun Anda tidak memiliki izin untuk transaksi Barang Masuk.", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapped


def keluar_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        if g.current_user["role"] not in ("admin", "operator_keluar"):
            flash("Akses ditolak. Akun Anda tidak memiliki izin untuk transaksi Barang Keluar.", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapped


def cetak_barcode_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        if g.current_user["role"] not in ("admin", "operator_masuk"):
            flash("Akses ditolak. Cetak label barcode hanya dapat dilakukan oleh Admin dan Operator 1 (Barang Masuk).", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapped


def scan_barcode_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if g.get("current_user") is None:
            next_url = request.full_path if request.query_string else request.path
            return redirect(url_for("login", next=next_url))
        if g.current_user["role"] not in ("admin", "operator_keluar"):
            if request.path.startswith("/api/"):
                return jsonify({"found": False, "message": "Akses ditolak. Scan barcode hanya untuk Admin dan Operator 2 (Barang Keluar)."}), 403
            flash("Akses ditolak. Fitur Scan Barcode hanya dapat diakses oleh Admin dan Operator 2 (Barang Keluar).", "error")
            return redirect(url_for("dashboard"))
        return view_func(*args, **kwargs)

    return wrapped


def get_local_ip() -> str:
    """Deteksi alamat IP lokal (LAN/Wi-Fi) perangkat agar bisa diakses perangkat lain."""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except OSError:
        try:
            ip = socket.gethostbyname(socket.gethostname())
        except OSError:
            ip = "127.0.0.1"
    finally:
        s.close()
    return ip


def format_ketebalan(val) -> str:
    try:
        f = float(val)
        return str(int(f)) if f.is_integer() else f"{f:g}"
    except (TypeError, ValueError):
        return str(val)


@app.context_processor
def inject_globals():
    current_user = g.get("current_user")
    role = current_user["role"] if current_user else None
    return {
        "today_iso": date.today().isoformat(),
        "local_ip": get_local_ip(),
        "server_port": 5000,
        "format_ketebalan": format_ketebalan,
        "current_user": current_user,
        "is_admin": role == "admin",
        "can_masuk": role in ("admin", "operator_masuk"),
        "can_keluar": role in ("admin", "operator_keluar"),
        "can_cetak_barcode": role in ("admin", "operator_masuk"),
        "can_scan_barcode": role in ("admin", "operator_keluar"),
        "role_label": VALID_ROLES.get(role, ""),
    }


# ==============================================================================
# 0. AUTENTIKASI (LOGIN / LOGOUT / GANTI PASSWORD) & MANAJEMEN PENGGUNA (ADMIN)
# ==============================================================================
@app.route("/login", methods=["GET", "POST"])
def login():
    if g.get("current_user") is not None:
        return redirect(url_for("dashboard"))

    next_url = request.args.get("next") or request.form.get("next") or ""

    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")

        if not username or not password:
            flash("Username dan password wajib diisi.", "error")
            return render_template("login.html", next_url=next_url, last_username=username)

        conn = get_db_connection()
        try:
            user = conn.execute(
                "SELECT id, username, nama_lengkap, password_hash, role, is_active FROM users WHERE LOWER(username) = ?",
                (username,),
            ).fetchone()
        finally:
            conn.close()

        if user is None or not check_password_hash(user["password_hash"], password):
            flash("Username atau password salah.", "error")
            return render_template("login.html", next_url=next_url, last_username=username)

        if not user["is_active"]:
            flash("Akun Anda sedang dinonaktifkan. Hubungi Admin.", "error")
            return render_template("login.html", next_url=next_url, last_username=username)

        session.clear()
        session["user_id"] = user["id"]
        role_label = VALID_ROLES.get(user["role"], user["role"])
        flash(f"Selamat datang, {user['nama_lengkap']} ({role_label}).", "success")

        if next_url and next_url.startswith("/") and not next_url.startswith("//"):
            return redirect(next_url)
        return redirect(url_for("dashboard"))

    return render_template("login.html", next_url=next_url, last_username="")


@app.route("/logout", methods=["POST", "GET"])
def logout():
    session.clear()
    flash("Anda telah keluar dari sistem.", "success")
    return redirect(url_for("login"))


@app.route("/ganti-password", methods=["POST"])
@login_required
def ganti_password():
    password_lama = request.form.get("password_lama", "")
    password_baru = request.form.get("password_baru", "")
    konfirmasi = request.form.get("konfirmasi_password", "")
    redirect_to = request.referrer or url_for("dashboard")

    if not password_lama or not password_baru:
        flash("Password lama dan password baru wajib diisi.", "error")
        return redirect(redirect_to)

    if len(password_baru) < 4:
        flash("Password baru minimal 4 karakter.", "error")
        return redirect(redirect_to)

    if password_baru != konfirmasi:
        flash("Konfirmasi password baru tidak cocok.", "error")
        return redirect(redirect_to)

    conn = get_db_connection()
    try:
        user = conn.execute(
            "SELECT id, password_hash FROM users WHERE id = ?",
            (g.current_user["id"],),
        ).fetchone()
        if not user or not check_password_hash(user["password_hash"], password_lama):
            flash("Password lama salah.", "error")
            return redirect(redirect_to)

        conn.execute(
            "UPDATE users SET password_hash = ? WHERE id = ?",
            (generate_password_hash(password_baru), user["id"]),
        )
        conn.commit()
        flash("Password Anda berhasil diperbarui.", "success")
    finally:
        conn.close()

    return redirect(redirect_to)


@app.route("/pengguna")
@admin_required
def kelola_pengguna():
    conn = get_db_connection()
    try:
        users = conn.execute(
            """
            SELECT id, username, nama_lengkap, role, is_active, created_at
            FROM users
            ORDER BY CASE role
                WHEN 'admin' THEN 0
                WHEN 'operator_masuk' THEN 1
                ELSE 2
            END, username ASC
            """
        ).fetchall()
        return render_template("pengguna.html", users=users)
    finally:
        conn.close()


@app.route("/pengguna/tambah", methods=["POST"])
@admin_required
def tambah_pengguna():
    username = request.form.get("username", "").strip().lower()
    nama_lengkap = request.form.get("nama_lengkap", "").strip()
    password = request.form.get("password", "")
    role = request.form.get("role", "operator_masuk").strip().lower()

    if not username or not nama_lengkap or not password:
        flash("Username, nama lengkap, dan password wajib diisi.", "error")
        return redirect(url_for("kelola_pengguna"))

    if " " in username or len(username) < 3:
        flash("Username minimal 3 karakter dan tidak boleh mengandung spasi.", "error")
        return redirect(url_for("kelola_pengguna"))

    if len(password) < 4:
        flash("Password minimal 4 karakter.", "error")
        return redirect(url_for("kelola_pengguna"))

    if role not in VALID_ROLES:
        flash("Role tidak valid. Pilih Admin, Operator Barang Masuk, atau Operator Barang Keluar.", "error")
        return redirect(url_for("kelola_pengguna"))

    conn = get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO users (username, nama_lengkap, password_hash, role, is_active)
            VALUES (?, ?, ?, ?, 1)
            """,
            (username, nama_lengkap, generate_password_hash(password), role),
        )
        conn.commit()
        flash(f"Akun '{username}' ({VALID_ROLES[role]}) berhasil dibuat.", "success")
    except sqlite3.IntegrityError:
        flash(f"Username '{username}' sudah terdaftar. Gunakan username lain.", "error")
    finally:
        conn.close()

    return redirect(url_for("kelola_pengguna"))


@app.route("/pengguna/edit/<int:user_id>", methods=["POST"])
@admin_required
def edit_pengguna(user_id: int):
    nama_lengkap = request.form.get("nama_lengkap", "").strip()
    role = request.form.get("role", "operator_masuk").strip().lower()
    is_active = 1 if request.form.get("is_active") == "1" else 0
    password_baru = request.form.get("password_baru", "")

    if not nama_lengkap or role not in VALID_ROLES:
        flash("Nama lengkap dan role harus valid.", "error")
        return redirect(url_for("kelola_pengguna"))

    if password_baru and len(password_baru) < 4:
        flash("Password baru minimal 4 karakter.", "error")
        return redirect(url_for("kelola_pengguna"))

    conn = get_db_connection()
    try:
        target = conn.execute(
            "SELECT id, username, role, is_active FROM users WHERE id = ?", (user_id,)
        ).fetchone()
        if not target:
            flash("Pengguna tidak ditemukan.", "error")
            return redirect(url_for("kelola_pengguna"))

        # Proteksi: admin tidak boleh menonaktifkan / menurunkan role dirinya sendiri
        if target["id"] == g.current_user["id"] and (role != "admin" or is_active == 0):
            flash("Anda tidak dapat menonaktifkan atau mengubah role akun Admin yang sedang dipakai.", "error")
            return redirect(url_for("kelola_pengguna"))

        # Proteksi: minimal harus tetap ada 1 admin aktif
        if target["role"] == "admin" and (role != "admin" or is_active == 0):
            admin_aktif = conn.execute(
                "SELECT COUNT(*) FROM users WHERE role = 'admin' AND is_active = 1 AND id != ?",
                (user_id,),
            ).fetchone()[0]
            if admin_aktif == 0:
                flash("Harus tersisa minimal 1 akun Admin aktif.", "error")
                return redirect(url_for("kelola_pengguna"))

        if password_baru:
            conn.execute(
                """
                UPDATE users
                SET nama_lengkap = ?, role = ?, is_active = ?, password_hash = ?
                WHERE id = ?
                """,
                (nama_lengkap, role, is_active, generate_password_hash(password_baru), user_id),
            )
        else:
            conn.execute(
                """
                UPDATE users
                SET nama_lengkap = ?, role = ?, is_active = ?
                WHERE id = ?
                """,
                (nama_lengkap, role, is_active, user_id),
            )
        conn.commit()
        flash(f"Data pengguna '{target['username']}' berhasil diperbarui.", "success")
    finally:
        conn.close()

    return redirect(url_for("kelola_pengguna"))


@app.route("/pengguna/hapus/<int:user_id>", methods=["POST"])
@admin_required
def hapus_pengguna(user_id: int):
    if user_id == g.current_user["id"]:
        flash("Anda tidak dapat menghapus akun Anda sendiri yang sedang login.", "error")
        return redirect(url_for("kelola_pengguna"))

    conn = get_db_connection()
    try:
        target = conn.execute(
            "SELECT id, username, role FROM users WHERE id = ?", (user_id,)
        ).fetchone()
        if not target:
            flash("Pengguna tidak ditemukan.", "error")
            return redirect(url_for("kelola_pengguna"))

        if target["role"] == "admin":
            admin_lain = conn.execute(
                "SELECT COUNT(*) FROM users WHERE role = 'admin' AND is_active = 1 AND id != ?",
                (user_id,),
            ).fetchone()[0]
            if admin_lain == 0:
                flash("Tidak dapat menghapus satu-satunya Admin aktif.", "error")
                return redirect(url_for("kelola_pengguna"))

        conn.execute("DELETE FROM users WHERE id = ?", (user_id,))
        conn.commit()
        flash(f"Akun '{target['username']}' berhasil dihapus.", "success")
    finally:
        conn.close()

    return redirect(url_for("kelola_pengguna"))


def fetch_stok_ringkasan(conn: sqlite3.Connection, search_q: str = ""):
    """Ambil daftar seluruh item GRC beserta total stok tersedia dan jumlah batch aktif."""
    params = []
    where_clause = ""
    if search_q:
        like = f"%{search_q}%"
        where_clause = "WHERE p.kode_item LIKE ? OR p.nama_produk LIKE ? OR p.ukuran LIKE ?"
        params.extend([like, like, like])

    query = f"""
        SELECT
            p.id,
            p.kode_item,
            p.nama_produk,
            p.ukuran,
            p.ketebalan,
            p.satuan,
            p.isi_per_palet,
            p.stok_minimum,
            COALESCE(SUM(CASE WHEN m.sisa_stok > 0 THEN m.sisa_stok ELSE 0 END), 0) AS total_stok,
            COUNT(CASE WHEN m.sisa_stok > 0 THEN 1 END) AS jumlah_batch_aktif,
            MIN(CASE WHEN m.sisa_stok > 0 THEN m.tanggal_masuk END) AS tanggal_batch_tertua
        FROM produk_grc p
        LEFT JOIN barang_masuk m ON m.kode_item = p.kode_item
        {where_clause}
        GROUP BY p.id
        ORDER BY p.kode_item ASC
    """
    return conn.execute(query, params).fetchall()


def fetch_detail_fifo_map(conn: sqlite3.Connection, keluar_ids: list[int]) -> dict[int, list[dict]]:
    """Ambil detail pemotongan batch FIFO untuk daftar barang_keluar_id."""
    if not keluar_ids:
        return {}
    placeholders = ",".join("?" for _ in keluar_ids)
    rows = conn.execute(
        f"""
        SELECT barang_keluar_id, barang_masuk_id, no_batch, tanggal_masuk, lokasi_blok, jumlah_diambil
        FROM detail_keluar_fifo
        WHERE barang_keluar_id IN ({placeholders})
        ORDER BY id ASC
        """,
        keluar_ids,
    ).fetchall()
    result: dict[int, list[dict]] = {}
    for r in rows:
        result.setdefault(r["barang_keluar_id"], []).append(dict(r))
    return result


def fetch_filtered_transaksi(
    conn: sqlite3.Connection,
    tanggal_mulai: str = "",
    tanggal_selesai: str = "",
    q: str = "",
    jenis: str = "semua",
):
    """Query riwayat transaksi barang masuk dan keluar berdasarkan filter."""
    riwayat_masuk = []
    riwayat_keluar = []
    detail_fifo_map: dict[int, list[dict]] = {}

    if jenis in ("semua", "masuk"):
        conds = []
        params = []
        if tanggal_mulai:
            conds.append("m.tanggal_masuk >= ?")
            params.append(tanggal_mulai)
        if tanggal_selesai:
            conds.append("m.tanggal_masuk <= ?")
            params.append(tanggal_selesai)
        if q:
            like = f"%{q}%"
            conds.append(
                "(m.kode_item LIKE ? OR p.nama_produk LIKE ? OR m.no_batch LIKE ? OR m.lokasi_blok LIKE ? OR m.keterangan LIKE ?)"
            )
            params.extend([like, like, like, like, like])
        where_sql = f"WHERE {' AND '.join(conds)}" if conds else ""
        riwayat_masuk = conn.execute(
            f"""
            SELECT m.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            {where_sql}
            ORDER BY m.tanggal_masuk DESC, m.id DESC
            """,
            params,
        ).fetchall()

    if jenis in ("semua", "keluar"):
        conds = []
        params = []
        if tanggal_mulai:
            conds.append("k.tanggal_keluar >= ?")
            params.append(tanggal_mulai)
        if tanggal_selesai:
            conds.append("k.tanggal_keluar <= ?")
            params.append(tanggal_selesai)
        if q:
            like = f"%{q}%"
            conds.append(
                """(
                    k.kode_item LIKE ? OR p.nama_produk LIKE ? OR k.no_surat_jalan LIKE ? OR k.tujuan_keterangan LIKE ?
                    OR EXISTS (
                        SELECT 1 FROM detail_keluar_fifo d
                        WHERE d.barang_keluar_id = k.id AND (d.no_batch LIKE ? OR d.lokasi_blok LIKE ?)
                    )
                )"""
            )
            params.extend([like, like, like, like, like, like])
        where_sql = f"WHERE {' AND '.join(conds)}" if conds else ""
        riwayat_keluar = conn.execute(
            f"""
            SELECT k.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan
            FROM barang_keluar k
            JOIN produk_grc p ON p.kode_item = k.kode_item
            {where_sql}
            ORDER BY k.tanggal_keluar DESC, k.id DESC
            """,
            params,
        ).fetchall()

        keluar_ids = [r["id"] for r in riwayat_keluar]
        detail_fifo_map = fetch_detail_fifo_map(conn, keluar_ids)

    return riwayat_masuk, riwayat_keluar, detail_fifo_map


def style_excel_worksheet(ws, header_color: str = "1E3A8A") -> None:
    """Beri styling profesional (header tebal, warna latar, border, auto-width) pada sheet Excel."""
    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin_side = Side(border_style="thin", color="D1D5DB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = cell_border
            cell.alignment = Alignment(vertical="center")

    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 45)


# ==============================================================================
# 1. DASHBOARD RINGKASAN
# ==============================================================================
@app.route("/")
@login_required
def dashboard():
    today = date.today().isoformat()
    filter_item = request.args.get("kode_item", "").strip()
    filter_gedung = request.args.get("gedung", "").strip().upper()
    if filter_gedung not in DAFTAR_GEDUNG:
        filter_gedung = ""
    filter_lorong = request.args.get("lorong", "").strip()
    if not (filter_lorong.isdigit() and int(filter_lorong) in DAFTAR_LORONG):
        filter_lorong = ""

    conn = get_db_connection()
    try:
        total_jenis_item = conn.execute("SELECT COUNT(*) FROM produk_grc").fetchone()[0]
        total_stok_tersedia = conn.execute(
            "SELECT COALESCE(SUM(sisa_stok), 0) FROM barang_masuk WHERE sisa_stok > 0"
        ).fetchone()[0]
        masuk_hari_ini = conn.execute(
            "SELECT COALESCE(SUM(jumlah_masuk), 0) FROM barang_masuk WHERE tanggal_masuk = ?",
            (today,),
        ).fetchone()[0]
        keluar_hari_ini = conn.execute(
            "SELECT COALESCE(SUM(jumlah_keluar), 0) FROM barang_keluar WHERE tanggal_keluar = ?",
            (today,),
        ).fetchone()[0]

        # Peringatan Stok Minimum (total_stok <= stok_minimum)
        stok_semua = fetch_stok_ringkasan(conn)
        peringatan_stok = [
            dict(row) for row in stok_semua if row["total_stok"] <= row["stok_minimum"]
        ]
        peringatan_stok.sort(key=lambda x: (x["total_stok"] - x["stok_minimum"]))

        # Monitoring FIFO (sisa_stok > 0, urut dari tanggal_masuk terlama ke terbaru)
        fifo_params = []
        fifo_conds = []
        if filter_item:
            fifo_conds.append("m.kode_item = ?")
            fifo_params.append(filter_item)
        if filter_gedung:
            fifo_conds.append("m.gedung = ?")
            fifo_params.append(filter_gedung)
        if filter_lorong:
            fifo_conds.append("m.lorong = ?")
            fifo_params.append(int(filter_lorong))
        fifo_filter_sql = ("AND " + " AND ".join(fifo_conds)) if fifo_conds else ""

        fifo_rows = conn.execute(
            f"""
            SELECT
                m.id,
                m.tanggal_masuk,
                m.kode_item,
                m.no_batch,
                m.lokasi_blok,
                m.jumlah_masuk,
                m.sisa_stok,
                m.keterangan,
                p.nama_produk,
                p.ukuran,
                p.ketebalan,
                p.satuan
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            WHERE m.sisa_stok > 0 {fifo_filter_sql}
            ORDER BY m.tanggal_masuk ASC, m.id ASC
            """,
            fifo_params,
        ).fetchall()

        today_date = date.today()
        rank_per_item: dict[str, int] = {}
        monitoring_fifo = []
        for r in fifo_rows:
            item = dict(r)
            kode = item["kode_item"]
            rank_per_item[kode] = rank_per_item.get(kode, 0) + 1
            item["prioritas_item"] = rank_per_item[kode]
            try:
                tgl_masuk = datetime.strptime(item["tanggal_masuk"], "%Y-%m-%d").date()
                item["umur_hari"] = max((today_date - tgl_masuk).days, 0)
            except ValueError:
                item["umur_hari"] = 0
            item["persen_sisa"] = round((item["sisa_stok"] / item["jumlah_masuk"]) * 100) if item["jumlah_masuk"] else 0
            monitoring_fifo.append(item)

        daftar_produk = conn.execute(
            "SELECT kode_item, nama_produk FROM produk_grc ORDER BY kode_item ASC"
        ).fetchall()

        return render_template(
            "dashboard.html",
            total_jenis_item=total_jenis_item,
            total_stok_tersedia=total_stok_tersedia,
            masuk_hari_ini=masuk_hari_ini,
            keluar_hari_ini=keluar_hari_ini,
            peringatan_stok=peringatan_stok,
            monitoring_fifo=monitoring_fifo,
            daftar_produk=daftar_produk,
            daftar_gedung=DAFTAR_GEDUNG,
            daftar_lorong=DAFTAR_LORONG,
            filter_item=filter_item,
            filter_gedung=filter_gedung,
            filter_lorong=filter_lorong,
        )
    finally:
        conn.close()


# ==============================================================================
# 2. MASTER DATA PRODUK GRC
# ==============================================================================
@app.route("/master")
@login_required
def master_produk():
    q = request.args.get("q", "").strip()
    conn = get_db_connection()
    try:
        produk_list = fetch_stok_ringkasan(conn, search_q=q)
        return render_template("master_produk.html", produk_list=produk_list, q=q)
    finally:
        conn.close()


@app.route("/master/tambah", methods=["POST"])
@admin_required
def tambah_produk():
    kode_item = request.form.get("kode_item", "").strip().upper()
    nama_produk = request.form.get("nama_produk", "").strip()
    ukuran = request.form.get("ukuran", "").strip()
    ketebalan_raw = request.form.get("ketebalan", "").strip()
    satuan = request.form.get("satuan", "Lembar").strip() or "Lembar"
    isi_palet_raw = request.form.get("isi_per_palet", "").strip()
    stok_minimum_raw = request.form.get("stok_minimum", "0").strip()

    if not kode_item or not nama_produk or not ukuran or not ketebalan_raw:
        flash("Semua field wajib diisi dengan benar.", "error")
        return redirect(url_for("master_produk"))

    default_palet = (
        DEFAULT_ISI_PALET_SUPERPANEL
        if ("superpanel" in nama_produk.lower() or "super panel" in nama_produk.lower())
        else DEFAULT_ISI_PALET_STANDAR
    )

    try:
        ketebalan = float(ketebalan_raw)
        isi_per_palet = int(isi_palet_raw) if isi_palet_raw else default_palet
        stok_minimum = int(stok_minimum_raw)
        if ketebalan <= 0 or isi_per_palet <= 0 or stok_minimum < 0:
            raise ValueError()
    except ValueError:
        flash("Ketebalan & isi per palet harus positif, dan stok minimum minimal 0.", "error")
        return redirect(url_for("master_produk"))

    conn = get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO produk_grc (kode_item, nama_produk, ukuran, ketebalan, satuan, isi_per_palet, stok_minimum)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (kode_item, nama_produk, ukuran, ketebalan, satuan, isi_per_palet, stok_minimum),
        )
        conn.commit()
        flash(f"Produk '{kode_item} - {nama_produk}' berhasil ditambahkan.", "success")
    except sqlite3.IntegrityError:
        flash(f"Kode item '{kode_item}' sudah terdaftar. Gunakan kode unik lain.", "error")
    finally:
        conn.close()

    return redirect(url_for("master_produk"))


@app.route("/master/edit/<int:produk_id>", methods=["POST"])
@admin_required
def edit_produk(produk_id: int):
    kode_item = request.form.get("kode_item", "").strip().upper()
    nama_produk = request.form.get("nama_produk", "").strip()
    ukuran = request.form.get("ukuran", "").strip()
    ketebalan_raw = request.form.get("ketebalan", "").strip()
    satuan = request.form.get("satuan", "Lembar").strip() or "Lembar"
    isi_palet_raw = request.form.get("isi_per_palet", "").strip()
    stok_minimum_raw = request.form.get("stok_minimum", "0").strip()

    if not kode_item or not nama_produk or not ukuran or not ketebalan_raw:
        flash("Semua field wajib diisi.", "error")
        return redirect(url_for("master_produk"))

    default_palet = (
        DEFAULT_ISI_PALET_SUPERPANEL
        if ("superpanel" in nama_produk.lower() or "super panel" in nama_produk.lower())
        else DEFAULT_ISI_PALET_STANDAR
    )

    try:
        ketebalan = float(ketebalan_raw)
        isi_per_palet = int(isi_palet_raw) if isi_palet_raw else default_palet
        stok_minimum = int(stok_minimum_raw)
        if ketebalan <= 0 or isi_per_palet <= 0 or stok_minimum < 0:
            raise ValueError()
    except ValueError:
        flash("Ketebalan & isi per palet harus positif, dan stok minimum minimal 0.", "error")
        return redirect(url_for("master_produk"))

    conn = get_db_connection()
    try:
        conn.execute(
            """
            UPDATE produk_grc
            SET kode_item = ?, nama_produk = ?, ukuran = ?, ketebalan = ?, satuan = ?,
                isi_per_palet = ?, stok_minimum = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (kode_item, nama_produk, ukuran, ketebalan, satuan, isi_per_palet, stok_minimum, produk_id),
        )
        conn.commit()
        flash(f"Data produk '{kode_item}' berhasil diperbarui.", "success")
    except sqlite3.IntegrityError:
        flash(f"Gagal memperbarui: kode item '{kode_item}' sudah digunakan produk lain.", "error")
    finally:
        conn.close()

    return redirect(url_for("master_produk"))


@app.route("/master/hapus/<int:produk_id>", methods=["POST"])
@admin_required
def hapus_produk(produk_id: int):
    conn = get_db_connection()
    try:
        produk = conn.execute(
            "SELECT kode_item, nama_produk FROM produk_grc WHERE id = ?", (produk_id,)
        ).fetchone()
        if not produk:
            flash("Produk tidak ditemukan.", "error")
            return redirect(url_for("master_produk"))

        kode = produk["kode_item"]
        ada_masuk = conn.execute(
            "SELECT COUNT(*) FROM barang_masuk WHERE kode_item = ?", (kode,)
        ).fetchone()[0]
        ada_keluar = conn.execute(
            "SELECT COUNT(*) FROM barang_keluar WHERE kode_item = ?", (kode,)
        ).fetchone()[0]

        if ada_masuk > 0 or ada_keluar > 0:
            flash(
                f"Produk '{kode}' tidak dapat dihapus karena sudah memiliki riwayat transaksi "
                f"({ada_masuk} masuk, {ada_keluar} keluar) demi menjaga integritas pelacakan FIFO.",
                "error",
            )
            return redirect(url_for("master_produk"))

        conn.execute("DELETE FROM produk_grc WHERE id = ?", (produk_id,))
        conn.commit()
        flash(f"Produk '{kode} - {produk['nama_produk']}' berhasil dihapus.", "success")
    finally:
        conn.close()

    return redirect(url_for("master_produk"))


# ==============================================================================
# 3. TRANSAKSI BARANG MASUK (INBOUND)
# ==============================================================================
@app.route("/masuk", methods=["GET", "POST"])
@masuk_required
def barang_masuk():
    conn = get_db_connection()
    try:
        if request.method == "POST":
            tanggal_masuk = request.form.get("tanggal_masuk", "").strip()
            kode_item = request.form.get("kode_item", "").strip().upper()
            no_batch = request.form.get("no_batch", "").strip().upper()
            gedung = request.form.get("gedung", "").strip().upper()
            lorong = request.form.get("lorong", "").strip()
            baris = request.form.get("baris", "1").strip() or "1"
            tingkat = request.form.get("tingkat", "1").strip() or "1"
            lokasi_blok = request.form.get("lokasi_blok", "").strip()
            jumlah_raw = request.form.get("jumlah_masuk", "").strip()
            keterangan = request.form.get("keterangan", "").strip()

            gedung_val = ""
            lorong_num = 0
            baris_num = 1
            tingkat_num = 1

            # Susun koordinat lokasi dari pilihan Gedung (A-G), Lorong (1-10), Baris (1-2), Tingkat (1-4)
            if gedung:
                if gedung not in DAFTAR_GEDUNG:
                    flash("Pilihan Gedung tidak valid. Pilih Gedung A hingga G.", "error")
                    return redirect(url_for("barang_masuk"))

                try:
                    lorong_num = int(lorong)
                    if lorong_num not in DAFTAR_LORONG:
                        raise ValueError()
                except ValueError:
                    flash("Nomor lorong tidak valid. Seluruh gedung (A–G) menggunakan Lorong 1 sampai 10.", "error")
                    return redirect(url_for("barang_masuk"))

                try:
                    baris_num = int(baris)
                    tingkat_num = int(tingkat)
                    if baris_num not in DAFTAR_BARIS or tingkat_num not in DAFTAR_TINGKAT:
                        raise ValueError()
                except ValueError:
                    flash("Baris harus 1–2 dan Tingkat Palet harus 1–4.", "error")
                    return redirect(url_for("barang_masuk"))

                gedung_val = gedung
                lokasi_blok = format_lokasi_lengkap(gedung_val, lorong_num, baris_num, tingkat_num)

            if not tanggal_masuk or not kode_item or not no_batch or not lokasi_blok or not jumlah_raw:
                flash("Harap lengkapi semua kolom wajib pada form Barang Masuk.", "error")
                return redirect(url_for("barang_masuk"))

            try:
                jumlah_masuk = int(jumlah_raw)
                if jumlah_masuk <= 0:
                    raise ValueError()
            except ValueError:
                flash("Jumlah masuk harus berupa bilangan bulat lebih dari 0.", "error")
                return redirect(url_for("barang_masuk"))

            produk = conn.execute(
                "SELECT kode_item, nama_produk, satuan FROM produk_grc WHERE kode_item = ?",
                (kode_item,),
            ).fetchone()
            if not produk:
                flash("Item GRC tidak valid.", "error")
                return redirect(url_for("barang_masuk"))

            operator_name = g.current_user["username"]
            cur = conn.execute(
                """
                INSERT INTO barang_masuk (
                    tanggal_masuk, kode_item, no_batch, gedung, lorong, baris, tingkat,
                    lokasi_blok, jumlah_masuk, sisa_stok, keterangan, operator
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    tanggal_masuk,
                    kode_item,
                    no_batch,
                    gedung_val,
                    lorong_num,
                    baris_num,
                    tingkat_num,
                    lokasi_blok,
                    jumlah_masuk,
                    jumlah_masuk,
                    keterangan,
                    operator_name,
                ),
            )
            new_batch_id = cur.lastrowid
            conn.commit()
            flash(
                f"Barang masuk berhasil dicatat: {jumlah_masuk} {produk['satuan']} {produk['nama_produk']} "
                f"(Batch: {no_batch}, Koordinat: {lokasi_blok}).",
                "success",
            )
            return redirect(url_for("barang_masuk", last_batch_id=new_batch_id))

        preselected_kode = request.args.get("kode_item", "").strip().upper()
        pre_gedung = request.args.get("gedung", "A").strip().upper()
        if pre_gedung not in DAFTAR_GEDUNG:
            pre_gedung = "A"
        pre_lorong_raw = request.args.get("lorong", "1").strip()
        pre_lorong = int(pre_lorong_raw) if pre_lorong_raw.isdigit() and int(pre_lorong_raw) in DAFTAR_LORONG else 1
        pre_baris_raw = request.args.get("baris", "1").strip()
        pre_baris = int(pre_baris_raw) if pre_baris_raw.isdigit() and int(pre_baris_raw) in DAFTAR_BARIS else 1
        pre_tingkat_raw = request.args.get("tingkat", "1").strip()
        pre_tingkat = int(pre_tingkat_raw) if pre_tingkat_raw.isdigit() and int(pre_tingkat_raw) in DAFTAR_TINGKAT else 1

        last_batch_id_raw = request.args.get("last_batch_id", "").strip()
        last_batch = None
        if last_batch_id_raw.isdigit():
            last_batch = conn.execute(
                "SELECT id, no_batch, lokasi_blok FROM barang_masuk WHERE id = ?",
                (int(last_batch_id_raw),),
            ).fetchone()

        # Data okupansi slot aktif berbasis kapasitas isi_per_palet (165 standar / 30 Superpanel)
        slot_rows = conn.execute(
            """
            SELECT m.gedung, m.lorong, m.baris, m.tingkat, m.kode_item, m.no_batch,
                   m.jumlah_masuk, m.sisa_stok, p.nama_produk, p.satuan, p.isi_per_palet
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            WHERE m.sisa_stok > 0 AND m.gedung != '' AND m.lorong > 0
            ORDER BY m.tanggal_masuk ASC, m.id ASC
            """
        ).fetchall()
        occupied_slots: dict[str, dict] = {}
        for r in slot_rows:
            key = f"{r['gedung']}-{r['lorong']}-{r['baris']}-{r['tingkat']}"
            kapasitas = max(int(r["isi_per_palet"] or DEFAULT_ISI_PALET_STANDAR), 1)
            entry = occupied_slots.setdefault(
                key,
                {"sisa_stok": 0, "kapasitas_palet": kapasitas, "ekivalen_palet": 0.0, "items": [], "batches": []},
            )
            entry["sisa_stok"] += r["sisa_stok"]
            entry["ekivalen_palet"] += r["sisa_stok"] / kapasitas
            if r["kode_item"] not in entry["items"]:
                entry["items"].append(r["kode_item"])
            entry["batches"].append(
                {
                    "no_batch": r["no_batch"],
                    "kode_item": r["kode_item"],
                    "nama_produk": r["nama_produk"],
                    "sisa_stok": r["sisa_stok"],
                    "isi_per_palet": kapasitas,
                    "satuan": r["satuan"],
                }
            )
        for entry in occupied_slots.values():
            entry["ekivalen_palet"] = round(entry["ekivalen_palet"], 2)
            entry["okupansi"] = klasifikasi_okupansi(entry["ekivalen_palet"], 1.0)

        produk_list = fetch_stok_ringkasan(conn)
        riwayat_masuk = conn.execute(
            """
            SELECT m.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            ORDER BY m.tanggal_masuk DESC, m.id DESC
            LIMIT 50
            """
        ).fetchall()

        return render_template(
            "barang_masuk.html",
            produk_list=produk_list,
            riwayat_masuk=riwayat_masuk,
            preselected_kode=preselected_kode,
            last_batch=last_batch,
            pre_gedung=pre_gedung,
            pre_lorong=pre_lorong,
            pre_baris=pre_baris,
            pre_tingkat=pre_tingkat,
            occupied_slots=occupied_slots,
            daftar_gedung=DAFTAR_GEDUNG,
            daftar_lorong=DAFTAR_LORONG,
            daftar_baris=DAFTAR_BARIS,
            daftar_tingkat=DAFTAR_TINGKAT,
        )
    finally:
        conn.close()


# ==============================================================================
# 4. TRANSAKSI BARANG KELUAR (OUTBOUND - METODE FIFO)
# ==============================================================================
@app.route("/keluar", methods=["GET", "POST"])
@keluar_required
def barang_keluar():
    conn = get_db_connection()
    try:
        if request.method == "POST":
            tanggal_keluar = request.form.get("tanggal_keluar", "").strip()
            kode_item = request.form.get("kode_item", "").strip().upper()
            jumlah_raw = request.form.get("jumlah_keluar", "").strip()
            no_surat_jalan = request.form.get("no_surat_jalan", "").strip().upper()
            tujuan_keterangan = request.form.get("tujuan_keterangan", "").strip()

            if not tanggal_keluar or not kode_item or not jumlah_raw or not no_surat_jalan:
                flash("Harap lengkapi semua kolom wajib pada form Barang Keluar.", "error")
                return redirect(url_for("barang_keluar"))

            try:
                jumlah_keluar = int(jumlah_raw)
                if jumlah_keluar <= 0:
                    raise ValueError()
            except ValueError:
                flash("Jumlah keluar harus berupa bilangan bulat lebih dari 0.", "error")
                return redirect(url_for("barang_keluar"))

            try:
                # BEGIN IMMEDIATE mengunci penulisan DB sementara agar transaksi FIFO atomik di jaringan LAN
                conn.execute("BEGIN IMMEDIATE")
                _, detail_terpotong = proses_barang_keluar_fifo(
                    conn,
                    tanggal_keluar,
                    kode_item,
                    jumlah_keluar,
                    no_surat_jalan,
                    tujuan_keterangan,
                    operator=g.current_user["username"],
                )
                conn.commit()

                ringkasan_batch = ", ".join(
                    f"{d['no_batch']} ({d['jumlah_diambil']} dari {d['lokasi_blok']})"
                    for d in detail_terpotong
                )
                flash(
                    f"Barang keluar berhasil ({no_surat_jalan}): {jumlah_keluar} unit {kode_item}. "
                    f"Pemotongan FIFO: {ringkasan_batch}.",
                    "success",
                )
            except ValueError as err:
                conn.rollback()
                flash(str(err), "error")
            except Exception as err:
                conn.rollback()
                flash(f"Terjadi kesalahan saat menyimpan transaksi keluar: {err}", "error")

            return redirect(url_for("barang_keluar"))

        produk_list = fetch_stok_ringkasan(conn)

        # Data batch aktif per item untuk simulasi FIFO real-time di frontend
        active_batches = conn.execute(
            """
            SELECT id, kode_item, no_batch, tanggal_masuk, lokasi_blok, sisa_stok
            FROM barang_masuk
            WHERE sisa_stok > 0
            ORDER BY tanggal_masuk ASC, id ASC
            """
        ).fetchall()
        batches_by_item: dict[str, list[dict]] = {}
        for b in active_batches:
            batches_by_item.setdefault(b["kode_item"], []).append(dict(b))

        riwayat_keluar = conn.execute(
            """
            SELECT k.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan
            FROM barang_keluar k
            JOIN produk_grc p ON p.kode_item = k.kode_item
            ORDER BY k.tanggal_keluar DESC, k.id DESC
            LIMIT 50
            """
        ).fetchall()
        detail_fifo_map = fetch_detail_fifo_map(conn, [r["id"] for r in riwayat_keluar])

        preselected_kode = request.args.get("kode_item", "").strip().upper()
        return render_template(
            "barang_keluar.html",
            produk_list=produk_list,
            batches_by_item=batches_by_item,
            riwayat_keluar=riwayat_keluar,
            detail_fifo_map=detail_fifo_map,
            preselected_kode=preselected_kode,
        )
    finally:
        conn.close()


# ==============================================================================
# 5. LAPORAN & EXPORT DATA (EXCEL & CSV)
# ==============================================================================
@app.route("/laporan")
@login_required
def laporan():
    tanggal_mulai = request.args.get("tanggal_mulai", "").strip()
    tanggal_selesai = request.args.get("tanggal_selesai", "").strip()
    q = request.args.get("q", "").strip()
    jenis = request.args.get("jenis", "semua").strip()
    if jenis not in ("semua", "masuk", "keluar"):
        jenis = "semua"

    conn = get_db_connection()
    try:
        stok_terkini = fetch_stok_ringkasan(conn, search_q=q)
        riwayat_masuk, riwayat_keluar, detail_fifo_map = fetch_filtered_transaksi(
            conn, tanggal_mulai, tanggal_selesai, q, jenis
        )

        total_qty_masuk = sum(r["jumlah_masuk"] for r in riwayat_masuk)
        total_qty_keluar = sum(r["jumlah_keluar"] for r in riwayat_keluar)

        return render_template(
            "laporan.html",
            tanggal_mulai=tanggal_mulai,
            tanggal_selesai=tanggal_selesai,
            q=q,
            jenis=jenis,
            stok_terkini=stok_terkini,
            riwayat_masuk=riwayat_masuk,
            riwayat_keluar=riwayat_keluar,
            detail_fifo_map=detail_fifo_map,
            total_qty_masuk=total_qty_masuk,
            total_qty_keluar=total_qty_keluar,
        )
    finally:
        conn.close()


def build_excel_bytes(sheets: list[tuple[str, list[str], list[list], str]]) -> io.BytesIO:
    """Bangun workbook Excel (.xlsx) multi-sheet langsung dengan openpyxl (pure Python)."""
    wb = Workbook()
    first = True
    for sheet_name, headers, rows, header_color in sheets:
        if first:
            ws = wb.active
            ws.title = sheet_name
            first = False
        else:
            ws = wb.create_sheet(title=sheet_name)

        ws.append(headers)
        for row in rows:
            ws.append(row)
        style_excel_worksheet(ws, header_color=header_color)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def build_csv_string(headers: list[str], rows: list[list]) -> str:
    """Bangun konten CSV UTF-8 dengan BOM agar rapi saat dibuka di Microsoft Excel."""
    buf = io.StringIO()
    buf.write("\ufeff")
    writer = csv.writer(buf)
    writer.writerow(headers)
    writer.writerows(rows)
    return buf.getvalue()


@app.route("/export/stok/xlsx")
@login_required
def export_stok_xlsx():
    q = request.args.get("q", "").strip()
    conn = get_db_connection()
    try:
        stok_rows = fetch_stok_ringkasan(conn, search_q=q)
        ringkasan_headers = [
            "Kode Item",
            "Nama Produk",
            "Ukuran",
            "Ketebalan (mm)",
            "Satuan",
            "Total Stok Tersedia",
            "Stok Minimum",
            "Status Stok",
            "Jumlah Batch Aktif",
            "Tanggal Batch Tertua",
        ]
        ringkasan_data = [
            [
                r["kode_item"],
                r["nama_produk"],
                r["ukuran"],
                r["ketebalan"],
                r["satuan"],
                r["total_stok"],
                r["stok_minimum"],
                "PERLU RESTOCK" if r["total_stok"] <= r["stok_minimum"] else "AMAN",
                r["jumlah_batch_aktif"],
                r["tanggal_batch_tertua"] or "-",
            ]
            for r in stok_rows
        ]

        batch_params = []
        batch_where = ""
        if q:
            like = f"%{q}%"
            batch_where = "AND (m.kode_item LIKE ? OR p.nama_produk LIKE ? OR m.no_batch LIKE ?)"
            batch_params.extend([like, like, like])

        batch_rows = conn.execute(
            f"""
            SELECT m.tanggal_masuk, m.kode_item, p.nama_produk, p.ukuran, p.ketebalan, p.satuan,
                   m.no_batch, m.lokasi_blok, m.jumlah_masuk, m.sisa_stok, m.keterangan
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            WHERE m.sisa_stok > 0 {batch_where}
            ORDER BY m.tanggal_masuk ASC, m.id ASC
            """,
            batch_params,
        ).fetchall()

        batch_headers = [
            "Tanggal Masuk (FIFO)",
            "Kode Item",
            "Nama Produk",
            "Ukuran",
            "Ketebalan (mm)",
            "No Batch",
            "Koordinat Lokasi",
            "Jumlah Masuk Awal",
            "Sisa Stok",
            "Satuan",
            "Keterangan",
        ]
        batch_data = [
            [
                r["tanggal_masuk"],
                r["kode_item"],
                r["nama_produk"],
                r["ukuran"],
                r["ketebalan"],
                r["no_batch"],
                r["lokasi_blok"],
                r["jumlah_masuk"],
                r["sisa_stok"],
                r["satuan"],
                r["keterangan"],
            ]
            for r in batch_rows
        ]

        output = build_excel_bytes(
            [
                ("Ringkasan Stok", ringkasan_headers, ringkasan_data, "1E3A8A"),
                ("Detail Batch FIFO", batch_headers, batch_data, "0F766E"),
            ]
        )
        filename = f"Laporan_Stok_GRC_{date.today().isoformat()}.xlsx"
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    finally:
        conn.close()


@app.route("/export/stok/csv")
@login_required
def export_stok_csv():
    q = request.args.get("q", "").strip()
    conn = get_db_connection()
    try:
        stok_rows = fetch_stok_ringkasan(conn, search_q=q)
        headers = [
            "Kode Item",
            "Nama Produk",
            "Ukuran",
            "Ketebalan (mm)",
            "Satuan",
            "Total Stok Tersedia",
            "Stok Minimum",
            "Status Stok",
            "Jumlah Batch Aktif",
            "Tanggal Batch Tertua",
        ]
        rows = [
            [
                r["kode_item"],
                r["nama_produk"],
                r["ukuran"],
                r["ketebalan"],
                r["satuan"],
                r["total_stok"],
                r["stok_minimum"],
                "PERLU RESTOCK" if r["total_stok"] <= r["stok_minimum"] else "AMAN",
                r["jumlah_batch_aktif"],
                r["tanggal_batch_tertua"] or "-",
            ]
            for r in stok_rows
        ]
        csv_data = build_csv_string(headers, rows)
        filename = f"Laporan_Stok_GRC_{date.today().isoformat()}.csv"
        return Response(
            csv_data,
            mimetype="text/csv; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={filename}"},
        )
    finally:
        conn.close()


@app.route("/export/transaksi/xlsx")
@login_required
def export_transaksi_xlsx():
    tanggal_mulai = request.args.get("tanggal_mulai", "").strip()
    tanggal_selesai = request.args.get("tanggal_selesai", "").strip()
    q = request.args.get("q", "").strip()
    jenis = request.args.get("jenis", "semua").strip()

    conn = get_db_connection()
    try:
        riwayat_masuk, riwayat_keluar, detail_fifo_map = fetch_filtered_transaksi(
            conn, tanggal_mulai, tanggal_selesai, q, jenis
        )

        masuk_headers = [
            "Tanggal Masuk",
            "Kode Item",
            "Nama Produk",
            "Ukuran",
            "Ketebalan (mm)",
            "No Batch",
            "Koordinat Lokasi",
            "Jumlah Masuk",
            "Sisa Stok Batch",
            "Satuan",
            "Keterangan",
        ]
        masuk_data = [
            [
                r["tanggal_masuk"],
                r["kode_item"],
                r["nama_produk"],
                r["ukuran"],
                r["ketebalan"],
                r["no_batch"],
                r["lokasi_blok"],
                r["jumlah_masuk"],
                r["sisa_stok"],
                r["satuan"],
                r["keterangan"],
            ]
            for r in riwayat_masuk
        ] or [["-", "-", "Tidak ada data barang masuk", "-", "-", "-", "-", 0, 0, "-", "-"]]

        keluar_headers = [
            "Tanggal Keluar",
            "No Surat Jalan",
            "Kode Item",
            "Nama Produk",
            "Ukuran",
            "Ketebalan (mm)",
            "Jumlah Keluar",
            "Satuan",
            "Tujuan / Keterangan",
            "Detail Pemotongan Batch (FIFO)",
        ]
        trace_headers = [
            "Tanggal Keluar",
            "No Surat Jalan",
            "Kode Item",
            "Nama Produk",
            "No Batch Terpotong",
            "Tanggal Masuk Batch",
            "Koordinat Lokasi",
            "Jumlah Diambil",
            "Satuan",
            "Tujuan / Keterangan",
        ]

        keluar_data = []
        trace_data = []
        for r in riwayat_keluar:
            details = detail_fifo_map.get(r["id"], [])
            ringkasan_fifo = "; ".join(
                f"{d['no_batch']} [{d['tanggal_masuk']}, {d['lokasi_blok']}] = {d['jumlah_diambil']}"
                for d in details
            )
            keluar_data.append(
                [
                    r["tanggal_keluar"],
                    r["no_surat_jalan"],
                    r["kode_item"],
                    r["nama_produk"],
                    r["ukuran"],
                    r["ketebalan"],
                    r["jumlah_keluar"],
                    r["satuan"],
                    r["tujuan_keterangan"],
                    ringkasan_fifo,
                ]
            )
            for d in details:
                trace_data.append(
                    [
                        r["tanggal_keluar"],
                        r["no_surat_jalan"],
                        r["kode_item"],
                        r["nama_produk"],
                        d["no_batch"],
                        d["tanggal_masuk"],
                        d["lokasi_blok"],
                        d["jumlah_diambil"],
                        r["satuan"],
                        r["tujuan_keterangan"],
                    ]
                )

        if not keluar_data:
            keluar_data = [["-", "-", "-", "Tidak ada data barang keluar", "-", "-", 0, "-", "-", "-"]]
        if not trace_data:
            trace_data = [["-", "-", "-", "Tidak ada data trace FIFO", "-", "-", "-", 0, "-", "-"]]

        output = build_excel_bytes(
            [
                ("Barang Masuk", masuk_headers, masuk_data, "047857"),
                ("Barang Keluar FIFO", keluar_headers, keluar_data, "B91C1C"),
                ("Detail Trace Batch", trace_headers, trace_data, "4338CA"),
            ]
        )
        filename = f"Riwayat_Transaksi_GRC_{date.today().isoformat()}.xlsx"
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    finally:
        conn.close()


@app.route("/export/transaksi/csv")
@login_required
def export_transaksi_csv():
    tanggal_mulai = request.args.get("tanggal_mulai", "").strip()
    tanggal_selesai = request.args.get("tanggal_selesai", "").strip()
    q = request.args.get("q", "").strip()
    jenis = request.args.get("jenis", "semua").strip()

    conn = get_db_connection()
    try:
        riwayat_masuk, riwayat_keluar, detail_fifo_map = fetch_filtered_transaksi(
            conn, tanggal_mulai, tanggal_selesai, q, jenis
        )

        gabungan = []
        for r in riwayat_masuk:
            gabungan.append(
                [
                    r["tanggal_masuk"],
                    "MASUK",
                    r["no_batch"],
                    r["kode_item"],
                    r["nama_produk"],
                    r["jumlah_masuk"],
                    r["satuan"],
                    f"Lokasi: {r['lokasi_blok']} (Sisa: {r['sisa_stok']})",
                    r["keterangan"],
                ]
            )
        for r in riwayat_keluar:
            details = detail_fifo_map.get(r["id"], [])
            fifo_info = "; ".join(
                f"{d['no_batch']} ({d['tanggal_masuk']}, {d['lokasi_blok']}): {d['jumlah_diambil']}"
                for d in details
            )
            gabungan.append(
                [
                    r["tanggal_keluar"],
                    "KELUAR (FIFO)",
                    r["no_surat_jalan"],
                    r["kode_item"],
                    r["nama_produk"],
                    r["jumlah_keluar"],
                    r["satuan"],
                    fifo_info,
                    r["tujuan_keterangan"],
                ]
            )

        gabungan.sort(key=lambda x: x[0], reverse=True)
        headers = [
            "Tanggal",
            "Jenis",
            "No Referensi (Batch / SJ)",
            "Kode Item",
            "Nama Produk",
            "Jumlah",
            "Satuan",
            "Koordinat / Detail FIFO",
            "Keterangan / Tujuan",
        ]
        csv_data = build_csv_string(headers, gabungan)
        filename = f"Riwayat_Transaksi_GRC_{date.today().isoformat()}.csv"
        return Response(
            csv_data,
            mimetype="text/csv; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={filename}"},
        )
    finally:
        conn.close()


# ==============================================================================
# 6. PEMETAAN GUDANG (GEDUNG A–G, LORONG 1–10, 4 TINGKAT PALET × 2 BARIS)
# ==============================================================================
def build_warehouse_map_data(conn: sqlite3.Connection, highlight_item: str = "") -> dict:
    """Bangun struktur pemetaan seluruh gudang berbasis kapasitas palet (165 standar / 30 Superpanel)."""
    rows = conn.execute(
        """
        SELECT
            m.id, m.tanggal_masuk, m.kode_item, m.no_batch,
            m.gedung, m.lorong, m.baris, m.tingkat, m.lokasi_blok,
            m.jumlah_masuk, m.sisa_stok, m.keterangan,
            p.nama_produk, p.ukuran, p.ketebalan, p.satuan, p.isi_per_palet
        FROM barang_masuk m
        JOIN produk_grc p ON p.kode_item = m.kode_item
        WHERE m.sisa_stok > 0 AND m.gedung != '' AND m.lorong > 0
        ORDER BY m.tanggal_masuk ASC, m.id ASC
        """
    ).fetchall()

    # Hitung urutan FIFO per item agar di peta langsung terlihat batch prioritas #1
    fifo_rank: dict[str, int] = {}
    slot_batches: dict[tuple[str, int, int, int], list[dict]] = {}
    for r in rows:
        item = dict(r)
        kode = item["kode_item"]
        fifo_rank[kode] = fifo_rank.get(kode, 0) + 1
        item["prioritas_fifo"] = fifo_rank[kode]
        kap = max(int(item.get("isi_per_palet") or DEFAULT_ISI_PALET_STANDAR), 1)
        item["isi_per_palet"] = kap
        item["ekivalen_palet"] = round(item["sisa_stok"] / kap, 2)
        item["persen_palet"] = min(round((item["sisa_stok"] / kap) * 100), 100)
        key = (item["gedung"], int(item["lorong"]), int(item["baris"]), int(item["tingkat"]))
        slot_batches.setdefault(key, []).append(item)

    gedung_list = []
    ringkasan_global = {
        "total_slot": len(DAFTAR_GEDUNG) * len(DAFTAR_LORONG) * KAPASITAS_SLOT_LORONG,
        "slot_terisi": 0,
        "total_palet": 0.0,
        "lorong_penuh": 0,
        "lorong_sedang": 0,
        "lorong_sedikit": 0,
        "lorong_kosong": 0,
    }

    for g_kode in DAFTAR_GEDUNG:
        lorong_list = []
        gedung_terisi = 0
        gedung_palet = 0.0
        gedung_total_lembar = 0
        gedung_kapasitas = len(DAFTAR_LORONG) * KAPASITAS_SLOT_LORONG
        gedung_match_count = 0

        for l_num in DAFTAR_LORONG:
            slots = {}
            lorong_terisi = 0
            lorong_palet = 0.0
            lorong_lembar = 0
            lorong_has_match = False

            for b_num in DAFTAR_BARIS:
                for t_num in DAFTAR_TINGKAT:
                    b_list = slot_batches.get((g_kode, l_num, b_num, t_num), [])
                    total_sisa = sum(x["sisa_stok"] for x in b_list)
                    kap_slot = b_list[0]["isi_per_palet"] if b_list else DEFAULT_ISI_PALET_STANDAR
                    ekiv_palet = sum(x["sisa_stok"] / max(x["isi_per_palet"], 1) for x in b_list)
                    has_match = bool(highlight_item and any(x["kode_item"] == highlight_item for x in b_list))
                    has_fifo1 = any(x["prioritas_fifo"] == 1 for x in b_list)

                    if total_sisa > 0:
                        lorong_terisi += 1
                        lorong_lembar += total_sisa
                        lorong_palet += min(ekiv_palet, 1.0)
                        okup = klasifikasi_okupansi(ekiv_palet, 1.0)
                    else:
                        okup = {"status": "kosong", "label": "Kosong", "persen": 0}

                    if has_match:
                        lorong_has_match = True
                        gedung_match_count += 1

                    slots[f"{b_num}-{t_num}"] = {
                        "gedung": g_kode,
                        "lorong": l_num,
                        "baris": b_num,
                        "tingkat": t_num,
                        "kode_koordinat": format_lokasi_lengkap(g_kode, l_num, b_num, t_num),
                        "barcode_lokasi": f"LOC:{g_kode}-{l_num}-B{b_num}-T{t_num}",
                        "total_sisa": total_sisa,
                        "kapasitas_palet": kap_slot,
                        "ekivalen_palet": round(ekiv_palet, 2),
                        "status": okup["status"],
                        "status_label": okup["label"],
                        "persen": okup["persen"],
                        "batches": b_list,
                        "has_match": has_match,
                        "has_fifo1": has_fifo1,
                    }

            okup_lorong = klasifikasi_okupansi(lorong_palet, KAPASITAS_SLOT_LORONG)
            ringkasan_global[f"lorong_{okup_lorong['status']}"] += 1
            gedung_terisi += lorong_terisi
            gedung_palet += lorong_palet
            gedung_total_lembar += lorong_lembar

            lorong_list.append(
                {
                    "gedung": g_kode,
                    "lorong": l_num,
                    "terisi": lorong_terisi,
                    "kapasitas": KAPASITAS_SLOT_LORONG,
                    "total_palet": round(lorong_palet, 2),
                    "total_lembar": lorong_lembar,
                    "status": okup_lorong["status"],
                    "status_label": okup_lorong["label"],
                    "persen": okup_lorong["persen"],
                    "has_match": lorong_has_match,
                    "slots": slots,
                }
            )

        okup_gedung = klasifikasi_okupansi(gedung_palet, gedung_kapasitas)
        ringkasan_global["slot_terisi"] += gedung_terisi
        ringkasan_global["total_palet"] = round(ringkasan_global["total_palet"] + gedung_palet, 2)
        gedung_list.append(
            {
                "gedung": g_kode,
                "terisi": gedung_terisi,
                "kapasitas": gedung_kapasitas,
                "total_palet": round(gedung_palet, 2),
                "total_lembar": gedung_total_lembar,
                "status": okup_gedung["status"],
                "status_label": okup_gedung["label"],
                "persen": okup_gedung["persen"],
                "match_count": gedung_match_count,
                "lorong_list": lorong_list,
            }
        )

    return {"gedung_list": gedung_list, "ringkasan": ringkasan_global}


@app.route("/peta-gudang")
@login_required
def peta_gudang():
    selected_gedung = request.args.get("gedung", "A").strip().upper()
    if selected_gedung not in DAFTAR_GEDUNG:
        selected_gedung = "A"
    highlight_item = request.args.get("kode_item", "").strip().upper()

    conn = get_db_connection()
    try:
        map_data = build_warehouse_map_data(conn, highlight_item=highlight_item)
        daftar_produk = conn.execute(
            "SELECT kode_item, nama_produk FROM produk_grc ORDER BY kode_item ASC"
        ).fetchall()
        gedung_aktif = next(
            (g_item for g_item in map_data["gedung_list"] if g_item["gedung"] == selected_gedung),
            map_data["gedung_list"][0],
        )

        return render_template(
            "peta_gudang.html",
            gedung_list=map_data["gedung_list"],
            gedung_aktif=gedung_aktif,
            ringkasan=map_data["ringkasan"],
            selected_gedung=selected_gedung,
            highlight_item=highlight_item,
            daftar_produk=daftar_produk,
            daftar_baris=DAFTAR_BARIS,
            daftar_tingkat_desc=list(reversed(DAFTAR_TINGKAT)),
        )
    finally:
        conn.close()


# ==============================================================================
# 7. FITUR BARCODE (SCANNER, LOOKUP API & CETAK LABEL CODE 128)
# ==============================================================================
@app.route("/scan")
@scan_barcode_required
def scan_barcode():
    return render_template("scan_barcode.html")


@app.route("/api/barcode/lookup")
@scan_barcode_required
def api_barcode_lookup():
    code = request.args.get("code", "").strip().upper()
    if not code:
        return jsonify({"found": False, "message": "Kode barcode kosong."}), 400

    conn = get_db_connection()
    try:
        # 1. Cek apakah barcode koordinat slot lokasi: LOC:A-1-B1-T1
        loc_match = re.fullmatch(r"LOC:([A-G])-(\d+)-B([12])-T([1-4])", code)
        if loc_match:
            g_kode = loc_match.group(1)
            l_num = int(loc_match.group(2))
            b_num = int(loc_match.group(3))
            t_num = int(loc_match.group(4))
            if l_num in DAFTAR_LORONG:
                slot_batches = conn.execute(
                    """
                    SELECT m.id, m.no_batch, m.kode_item, m.tanggal_masuk, m.jumlah_masuk, m.sisa_stok,
                           p.nama_produk, p.ukuran, p.ketebalan, p.satuan
                    FROM barang_masuk m
                    JOIN produk_grc p ON p.kode_item = m.kode_item
                    WHERE m.gedung = ? AND m.lorong = ? AND m.baris = ? AND m.tingkat = ? AND m.sisa_stok > 0
                    ORDER BY m.tanggal_masuk ASC, m.id ASC
                    """,
                    (g_kode, l_num, b_num, t_num),
                ).fetchall()
                return jsonify(
                    {
                        "found": True,
                        "type": "lokasi",
                        "code": code,
                        "gedung": g_kode,
                        "lorong": l_num,
                        "baris": b_num,
                        "tingkat": t_num,
                        "lokasi_blok": format_lokasi_lengkap(g_kode, l_num, b_num, t_num),
                        "batches": [dict(r) for r in slot_batches],
                    }
                )

        # 2. Cek apakah barcode Nomor Batch (LOT-...)
        batch = conn.execute(
            """
            SELECT m.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan, p.stok_minimum
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            WHERE UPPER(m.no_batch) = ?
            ORDER BY m.id DESC
            LIMIT 1
            """,
            (code,),
        ).fetchone()
        if batch:
            oldest = conn.execute(
                """
                SELECT id, no_batch, tanggal_masuk, lokasi_blok, sisa_stok
                FROM barang_masuk
                WHERE kode_item = ? AND sisa_stok > 0
                ORDER BY tanggal_masuk ASC, id ASC
                LIMIT 1
                """,
                (batch["kode_item"],),
            ).fetchone()
            total_stok_item = conn.execute(
                "SELECT COALESCE(SUM(sisa_stok), 0) FROM barang_masuk WHERE kode_item = ? AND sisa_stok > 0",
                (batch["kode_item"],),
            ).fetchone()[0]
            is_fifo_oldest = bool(oldest and oldest["id"] == batch["id"] and batch["sisa_stok"] > 0)
            return jsonify(
                {
                    "found": True,
                    "type": "batch",
                    "code": batch["no_batch"],
                    "batch": {
                        "id": batch["id"],
                        "no_batch": batch["no_batch"],
                        "tanggal_masuk": batch["tanggal_masuk"],
                        "gedung": batch["gedung"],
                        "lorong": batch["lorong"],
                        "baris": batch["baris"],
                        "tingkat": batch["tingkat"],
                        "lokasi_blok": batch["lokasi_blok"],
                        "jumlah_masuk": batch["jumlah_masuk"],
                        "sisa_stok": batch["sisa_stok"],
                        "keterangan": batch["keterangan"],
                    },
                    "produk": {
                        "kode_item": batch["kode_item"],
                        "nama_produk": batch["nama_produk"],
                        "ukuran": batch["ukuran"],
                        "ketebalan": batch["ketebalan"],
                        "satuan": batch["satuan"],
                        "total_stok": total_stok_item,
                    },
                    "fifo": {
                        "is_oldest": is_fifo_oldest,
                        "oldest_batch": dict(oldest) if oldest else None,
                    },
                }
            )

        # 3. Cek apakah barcode Kode Item Produk (GRC-...)
        produk = conn.execute(
            "SELECT * FROM produk_grc WHERE UPPER(kode_item) = ?",
            (code,),
        ).fetchone()
        if produk:
            active_batches = conn.execute(
                """
                SELECT id, no_batch, tanggal_masuk, gedung, lorong, baris, tingkat, lokasi_blok,
                       jumlah_masuk, sisa_stok
                FROM barang_masuk
                WHERE kode_item = ? AND sisa_stok > 0
                ORDER BY tanggal_masuk ASC, id ASC
                """,
                (produk["kode_item"],),
            ).fetchall()
            total_stok = sum(b["sisa_stok"] for b in active_batches)
            return jsonify(
                {
                    "found": True,
                    "type": "produk",
                    "code": produk["kode_item"],
                    "produk": {
                        "kode_item": produk["kode_item"],
                        "nama_produk": produk["nama_produk"],
                        "ukuran": produk["ukuran"],
                        "ketebalan": produk["ketebalan"],
                        "satuan": produk["satuan"],
                        "stok_minimum": produk["stok_minimum"],
                        "total_stok": total_stok,
                    },
                    "batches": [dict(b) for b in active_batches],
                }
            )

        return jsonify(
            {
                "found": False,
                "code": code,
                "message": f"Barcode '{code}' tidak ditemukan sebagai Kode Produk, No. Batch, maupun Koordinat Slot.",
            }
        )
    finally:
        conn.close()


@app.route("/barcode/cetak/batch/<int:batch_id>")
@cetak_barcode_required
def cetak_barcode_batch(batch_id: int):
    conn = get_db_connection()
    try:
        batch = conn.execute(
            """
            SELECT m.*, p.nama_produk, p.ukuran, p.ketebalan, p.satuan, p.isi_per_palet
            FROM barang_masuk m
            JOIN produk_grc p ON p.kode_item = m.kode_item
            WHERE m.id = ?
            """,
            (batch_id,),
        ).fetchone()
        if not batch:
            flash("Data batch tidak ditemukan.", "error")
            return redirect(url_for("dashboard"))

        labels = [
            {
                "jenis": "BATCH / PALET",
                "barcode_value": batch["no_batch"],
                "judul": batch["nama_produk"],
                "subjudul": f"{batch['kode_item']} • {batch['ukuran']} ({format_ketebalan(batch['ketebalan'])} mm)",
                "meta1": f"Koordinat: {batch['lokasi_blok']} • Kapasitas: {batch['isi_per_palet']} {batch['satuan']}/Palet",
                "meta2": f"Tgl Masuk (FIFO): {batch['tanggal_masuk']} • Qty: {batch['jumlah_masuk']} {batch['satuan']} (Sisa: {batch['sisa_stok']})",
            }
        ]
        return render_template(
            "cetak_barcode.html",
            page_title=f"Label Barcode Batch {batch['no_batch']}",
            labels=labels,
        )
    finally:
        conn.close()


@app.route("/barcode/cetak/produk")
@cetak_barcode_required
def cetak_barcode_produk():
    kode = request.args.get("kode_item", "").strip().upper()
    conn = get_db_connection()
    try:
        if kode:
            rows = conn.execute(
                "SELECT * FROM produk_grc WHERE kode_item = ?", (kode,)
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM produk_grc ORDER BY kode_item ASC"
            ).fetchall()

        labels = [
            {
                "jenis": "PRODUK GRC",
                "barcode_value": p["kode_item"],
                "judul": p["nama_produk"],
                "subjudul": f"Ukuran: {p['ukuran']} • Tebal: {format_ketebalan(p['ketebalan'])} mm",
                "meta1": f"Isi/Palet: {p['isi_per_palet']} {p['satuan']} • Stok Min: {p['stok_minimum']}",
                "meta2": "Scan QR / Barcode oleh Operator 2 saat Barang Keluar",
            }
            for p in rows
        ]
        title = f"Label Barcode Produk {kode}" if kode else "Semua Label Barcode Produk GRC"
        return render_template("cetak_barcode.html", page_title=title, labels=labels)
    finally:
        conn.close()


@app.route("/barcode/cetak/lokasi/<gedung>/<int:lorong>")
@cetak_barcode_required
def cetak_barcode_lokasi(gedung: str, lorong: int):
    g_kode = gedung.strip().upper()
    if g_kode not in DAFTAR_GEDUNG or lorong not in DAFTAR_LORONG:
        flash("Koordinat gedung/lorong tidak valid.", "error")
        return redirect(url_for("peta_gudang"))

    labels = []
    for b_num in DAFTAR_BARIS:
        for t_num in DAFTAR_TINGKAT:
            labels.append(
                {
                    "jenis": "KOORDINAT SLOT PALET",
                    "barcode_value": f"LOC:{g_kode}-{lorong}-B{b_num}-T{t_num}",
                    "judul": f"GEDUNG {g_kode} — LORONG {lorong}",
                    "subjudul": f"Baris {b_num} • Tingkat Palet {t_num}",
                    "meta1": format_lokasi_lengkap(g_kode, lorong, b_num, t_num),
                    "meta2": "Tempel di tiang/area slot palet gudang",
                }
            )
    return render_template(
        "cetak_barcode.html",
        page_title=f"Label Slot Gedung {g_kode} Lorong {lorong}",
        labels=labels,
    )


if __name__ == "__main__":
    init_db()
    lan_ip = get_local_ip()
    print("=" * 64)
    print("  SISTEM MANAJEMEN STOK GUDANG GRC (METODE FIFO)")
    print("=" * 64)
    print(f"  Database SQLite : {DB_PATH}")
    print(f"  Akses Lokal     : http://127.0.0.1:5000")
    print(f"  Akses Jaringan  : http://{lan_ip}:5000  (Buka di HP/PC satu Wi-Fi)")
    print("=" * 64)
    app.run(host="0.0.0.0", port=5000, debug=False)
