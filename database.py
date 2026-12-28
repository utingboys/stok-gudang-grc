import os
import re
import sqlite3
from datetime import date, timedelta

from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "stok_grc.db")

DAFTAR_GEDUNG = ["A", "B", "C", "D", "E", "F", "G"]
DAFTAR_LORONG = list(range(1, 11))
DAFTAR_BARIS = [1, 2]            # 2 baris per lorong
DAFTAR_TINGKAT = [1, 2, 3, 4]    # 4 tingkat palet per baris (total 8 slot palet/lorong)
KAPASITAS_SLOT_LORONG = len(DAFTAR_BARIS) * len(DAFTAR_TINGKAT)
DEFAULT_ISI_PALET_STANDAR = 165
DEFAULT_ISI_PALET_SUPERPANEL = 30


def format_lokasi_lengkap(gedung: str, lorong: int, baris: int, tingkat: int) -> str:
    return f"Gedung {gedung} - Lorong {lorong} - B{baris}/T{tingkat}"


def klasifikasi_okupansi(terisi: float, kapasitas: float) -> dict:
    """Klasifikasi kode warna gudang: Kosong, Hijau (Sedikit), Oranye (Sedang), Merah (Penuh)."""
    if kapasitas <= 0 or terisi <= 0:
        return {"status": "kosong", "label": "Kosong", "persen": 0}
    rasio = min(terisi / kapasitas, 1.0)
    persen = round(rasio * 100)
    if rasio >= 0.80:
        return {"status": "penuh", "label": "Penuh", "persen": persen}
    if rasio >= 0.40:
        return {"status": "sedang", "label": "Sedang", "persen": persen}
    return {"status": "sedikit", "label": "Sedikit", "persen": persen}


def get_db_connection(db_path: str = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db(db_path: str = DB_PATH) -> None:
    """Inisialisasi tabel SQLite dan isi data contoh (dummy data) jika masih kosong."""
    conn = get_db_connection(db_path)
    try:
        cursor = conn.cursor()

        # 1. Master Data Produk GRC
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS produk_grc (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kode_item TEXT UNIQUE NOT NULL,
                nama_produk TEXT NOT NULL,
                ukuran TEXT NOT NULL,
                ketebalan REAL NOT NULL,
                satuan TEXT NOT NULL DEFAULT 'Lembar',
                isi_per_palet INTEGER NOT NULL DEFAULT 165,
                stok_minimum INTEGER NOT NULL DEFAULT 0,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        # 2. Transaksi Barang Masuk (sekaligus ledger batch untuk FIFO)
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS barang_masuk (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tanggal_masuk TEXT NOT NULL,
                kode_item TEXT NOT NULL,
                no_batch TEXT NOT NULL,
                lokasi_blok TEXT NOT NULL,
                jumlah_masuk INTEGER NOT NULL CHECK (jumlah_masuk > 0),
                sisa_stok INTEGER NOT NULL CHECK (sisa_stok >= 0),
                keterangan TEXT DEFAULT '',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (kode_item) REFERENCES produk_grc (kode_item) ON UPDATE CASCADE
            )
            """
        )

        # 3. Transaksi Barang Keluar (Header Surat Jalan)
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS barang_keluar (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tanggal_keluar TEXT NOT NULL,
                kode_item TEXT NOT NULL,
                jumlah_keluar INTEGER NOT NULL CHECK (jumlah_keluar > 0),
                no_surat_jalan TEXT NOT NULL,
                tujuan_keterangan TEXT DEFAULT '',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (kode_item) REFERENCES produk_grc (kode_item) ON UPDATE CASCADE
            )
            """
        )

        # 4. Detail Pemotongan Batch FIFO per Transaksi Barang Keluar
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS detail_keluar_fifo (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                barang_keluar_id INTEGER NOT NULL,
                barang_masuk_id INTEGER NOT NULL,
                no_batch TEXT NOT NULL,
                tanggal_masuk TEXT NOT NULL,
                lokasi_blok TEXT NOT NULL,
                jumlah_diambil INTEGER NOT NULL CHECK (jumlah_diambil > 0),
                FOREIGN KEY (barang_keluar_id) REFERENCES barang_keluar (id) ON DELETE CASCADE,
                FOREIGN KEY (barang_masuk_id) REFERENCES barang_masuk (id)
            )
            """
        )

        # 5. Tabel Pengguna (Admin, Operator Masuk, Operator Keluar)
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                nama_lengkap TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK (role IN ('admin', 'operator_masuk', 'operator_keluar')),
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        # Migrasi aman tabel users lama (role 'user' -> 'operator_masuk' & 'operator_keluar')
        _migrate_users_roles_if_needed(conn)

        # Migrasi aman: tambahkan kolom isi_per_palet pada produk_grc (165 standar, 30 Superpanel)
        produk_cols = {row["name"] for row in cursor.execute("PRAGMA table_info(produk_grc)").fetchall()}
        if "isi_per_palet" not in produk_cols:
            cursor.execute(
                f"ALTER TABLE produk_grc ADD COLUMN isi_per_palet INTEGER NOT NULL DEFAULT {DEFAULT_ISI_PALET_STANDAR}"
            )
            cursor.execute(
                """
                UPDATE produk_grc
                SET isi_per_palet = ?
                WHERE LOWER(nama_produk) LIKE '%superpanel%'
                   OR LOWER(nama_produk) LIKE '%super panel%'
                   OR UPPER(kode_item) LIKE '%SPL%'
                """,
                (DEFAULT_ISI_PALET_SUPERPANEL,),
            )

        # Migrasi aman: tambahkan kolom operator & koordinat palet (gedung, lorong, baris, tingkat)
        masuk_cols = {row["name"] for row in cursor.execute("PRAGMA table_info(barang_masuk)").fetchall()}
        if "operator" not in masuk_cols:
            cursor.execute("ALTER TABLE barang_masuk ADD COLUMN operator TEXT DEFAULT ''")
        if "gedung" not in masuk_cols:
            cursor.execute("ALTER TABLE barang_masuk ADD COLUMN gedung TEXT DEFAULT ''")
        if "lorong" not in masuk_cols:
            cursor.execute("ALTER TABLE barang_masuk ADD COLUMN lorong INTEGER DEFAULT 0")
        if "baris" not in masuk_cols:
            cursor.execute("ALTER TABLE barang_masuk ADD COLUMN baris INTEGER DEFAULT 1")
        if "tingkat" not in masuk_cols:
            cursor.execute("ALTER TABLE barang_masuk ADD COLUMN tingkat INTEGER DEFAULT 1")

        keluar_cols = {row["name"] for row in cursor.execute("PRAGMA table_info(barang_keluar)").fetchall()}
        if "operator" not in keluar_cols:
            cursor.execute("ALTER TABLE barang_keluar ADD COLUMN operator TEXT DEFAULT ''")

        _migrate_koordinat_palet_if_needed(conn)

        # Indeks untuk mempercepat query FIFO, peta gudang, dan filter laporan
        cursor.execute(
            "CREATE INDEX IF NOT EXISTS idx_masuk_fifo ON barang_masuk (kode_item, sisa_stok, tanggal_masuk, id)"
        )
        cursor.execute(
            "CREATE INDEX IF NOT EXISTS idx_masuk_koordinat ON barang_masuk (gedung, lorong, baris, tingkat, sisa_stok)"
        )
        cursor.execute(
            "CREATE INDEX IF NOT EXISTS idx_masuk_tanggal ON barang_masuk (tanggal_masuk)"
        )
        cursor.execute(
            "CREATE INDEX IF NOT EXISTS idx_keluar_tanggal ON barang_keluar (tanggal_keluar)"
        )

        # Seed akun default (admin & user/operator) jika tabel users masih kosong
        user_count = cursor.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        if user_count == 0:
            _seed_default_users(conn)

        # Seed dummy data jika tabel produk_grc masih kosong
        count = cursor.execute("SELECT COUNT(*) FROM produk_grc").fetchone()[0]
        if count == 0:
            _seed_dummy_data(conn)

        conn.commit()
    finally:
        conn.close()


def _migrate_users_roles_if_needed(conn: sqlite3.Connection) -> None:
    """Migrasi aman jika skema tabel users masih menggunakan role lama ('user')."""
    row = conn.execute(
        "SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'users'"
    ).fetchone()
    if not row or "operator_masuk" in (row["sql"] or ""):
        return

    cursor = conn.cursor()
    existing_rows = cursor.execute(
        "SELECT id, username, nama_lengkap, password_hash, role, is_active, created_at FROM users"
    ).fetchall()

    cursor.execute("ALTER TABLE users RENAME TO users_old")
    cursor.execute(
        """
        CREATE TABLE users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            nama_lengkap TEXT NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK (role IN ('admin', 'operator_masuk', 'operator_keluar')),
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    usernames_migrated = set()
    for u in existing_rows:
        uname = u["username"]
        nama = u["nama_lengkap"]
        role = u["role"]
        if role == "user":
            if uname == "operator":
                uname = "operator1"
                nama = "Operator 1 (Barang Masuk)"
            role = "operator_masuk"
        usernames_migrated.add(uname)
        cursor.execute(
            """
            INSERT INTO users (username, nama_lengkap, password_hash, role, is_active, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (uname, nama, u["password_hash"], role, u["is_active"], u["created_at"]),
        )

    if "operator1" not in usernames_migrated:
        cursor.execute(
            """
            INSERT INTO users (username, nama_lengkap, password_hash, role, is_active)
            VALUES (?, ?, ?, ?, 1)
            """,
            ("operator1", "Operator 1 (Barang Masuk)", generate_password_hash("user123"), "operator_masuk"),
        )
    if "operator2" not in usernames_migrated:
        cursor.execute(
            """
            INSERT INTO users (username, nama_lengkap, password_hash, role, is_active)
            VALUES (?, ?, ?, ?, 1)
            """,
            ("operator2", "Operator 2 (Barang Keluar)", generate_password_hash("user123"), "operator_keluar"),
        )

    cursor.execute("DROP TABLE users_old")


def _seed_default_users(conn: sqlite3.Connection) -> None:
    """Buat akun default Admin, Operator 1 (Barang Masuk), dan Operator 2 (Barang Keluar)."""
    default_users = [
        ("admin", "Administrator Gudang", generate_password_hash("admin123"), "admin", 1),
        ("operator1", "Operator 1 (Barang Masuk)", generate_password_hash("user123"), "operator_masuk", 1),
        ("operator2", "Operator 2 (Barang Keluar)", generate_password_hash("user123"), "operator_keluar", 1),
    ]
    conn.executemany(
        """
        INSERT INTO users (username, nama_lengkap, password_hash, role, is_active)
        VALUES (?, ?, ?, ?, ?)
        """,
        default_users,
    )


def _migrate_koordinat_palet_if_needed(conn: sqlite3.Connection) -> None:
    """Isi kolom gedung, lorong, baris, tingkat dari lokasi_blok untuk data lama secara aman."""
    cursor = conn.cursor()
    rows = cursor.execute(
        "SELECT id, lokasi_blok, gedung, lorong, baris, tingkat FROM barang_masuk WHERE gedung = '' OR lorong = 0 ORDER BY id ASC"
    ).fetchall()
    if not rows:
        return

    slot_counter: dict[tuple[str, int], int] = {}
    for r in rows:
        loc = r["lokasi_blok"] or ""
        match = re.search(
            r"Gedung\s+([A-G])\s*-\s*Lorong\s+(\d+)(?:\s*-\s*B(\d+)/T(\d+))?",
            loc,
            re.IGNORECASE,
        )
        if match:
            g = match.group(1).upper()
            l = int(match.group(2))
            if match.group(3) and match.group(4):
                b = max(1, min(2, int(match.group(3))))
                t = max(1, min(4, int(match.group(4))))
            else:
                idx = slot_counter.get((g, l), 0)
                b = 1 if (idx % 8) < 4 else 2
                t = (idx % 4) + 1
                slot_counter[(g, l)] = idx + 1
        else:
            g, l, b, t = "A", 1, 1, 1

        lokasi_baru = format_lokasi_lengkap(g, l, b, t)
        cursor.execute(
            "UPDATE barang_masuk SET gedung = ?, lorong = ?, baris = ?, tingkat = ?, lokasi_blok = ? WHERE id = ?",
            (g, l, b, t, lokasi_baru, r["id"]),
        )
        cursor.execute(
            "UPDATE detail_keluar_fifo SET lokasi_blok = ? WHERE barang_masuk_id = ?",
            (lokasi_baru, r["id"]),
        )


def _seed_dummy_data(conn: sqlite3.Connection) -> None:
    """Isi 5 jenis item GRC beserta contoh batch masuk dan keluar FIFO pada koordinat palet."""
    today = date.today()
    d_str = lambda days_ago: (today - timedelta(days=days_ago)).isoformat()

    produk_awal = [
        ("GRC-BRD-04", "GRC Board 4mm", "1220x2440 mm", 4.0, "Lembar", DEFAULT_ISI_PALET_STANDAR, 100),
        ("GRC-BRD-06", "GRC Board 6mm", "1220x2440 mm", 6.0, "Lembar", DEFAULT_ISI_PALET_STANDAR, 80),
        ("GRC-PLK-08", "GRC Plank Timber", "200x2440 mm", 8.0, "Lembar", DEFAULT_ISI_PALET_STANDAR, 150),
        ("GRC-SPL-09", "GRC Superpanel 9mm", "1220x2440 mm", 9.0, "Lembar", DEFAULT_ISI_PALET_SUPERPANEL, 50),
        ("GRC-SPL-15", "GRC Superpanel 15mm (Floor)", "1220x2440 mm", 15.0, "Lembar", DEFAULT_ISI_PALET_SUPERPANEL, 40),
    ]

    conn.executemany(
        """
        INSERT INTO produk_grc (kode_item, nama_produk, ukuran, ketebalan, satuan, isi_per_palet, stok_minimum)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        produk_awal,
    )

    # Contoh transaksi barang masuk (gedung A-G, lorong 1-10, baris 1-2, tingkat 1-4)
    masuk_awal = [
        (d_str(14), "GRC-BRD-04", "LOT-2026-A01", "A", 1, 1, 1, 120, 120, "Produksi Line 1 Shift Pagi"),
        (d_str(5), "GRC-BRD-04", "LOT-2026-A02", "A", 4, 1, 1, 150, 150, "Produksi Line 1 Shift Siang"),
        (d_str(10), "GRC-BRD-06", "LOT-2026-B01", "A", 8, 1, 1, 100, 100, "Kiriman Pabrik Karawang"),
        (d_str(18), "GRC-PLK-08", "LOT-2026-P01", "B", 2, 1, 1, 100, 100, "Produksi Line Plank"),
        (d_str(0), "GRC-PLK-08", "LOT-2026-P02", "C", 3, 2, 1, 180, 180, "Restock Produksi Hari Ini"),
        (d_str(12), "GRC-SPL-09", "LOT-2026-S01", "D", 1, 1, 2, 60, 60, "Produksi Superpanel Batch 1"),
        (d_str(7), "GRC-SPL-15", "LOT-2026-F01", "E", 2, 1, 1, 50, 50, "Produksi Panel Lantai"),
        (d_str(2), "GRC-SPL-15", "LOT-2026-F02", "G", 1, 2, 2, 45, 45, "Produksi Panel Lantai Tambahan"),
    ]

    conn.executemany(
        """
        INSERT INTO barang_masuk (
            tanggal_masuk, kode_item, no_batch, gedung, lorong, baris, tingkat, lokasi_blok,
            jumlah_masuk, sisa_stok, keterangan
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (tgl, kode, batch, g, l, b, t, format_lokasi_lengkap(g, l, b, t), jml, sisa, ket)
            for (tgl, kode, batch, g, l, b, t, jml, sisa, ket) in masuk_awal
        ],
    )

    # Contoh transaksi barang keluar menggunakan mekanisme FIFO agar data konsisten 100%
    contoh_keluar = [
        (d_str(3), "GRC-BRD-04", 50, "SJ/GRC/2026/001", "Proyek Ruko Cikarang - PT Bangun Jaya"),
        (d_str(1), "GRC-BRD-06", 45, "SJ/GRC/2026/002", "TB Sinar Abadi Bekasi"),
        (d_str(0), "GRC-PLK-08", 60, "SJ/GRC/2026/003", "Proyek Perumahan Cluster Melati"),
        (d_str(0), "GRC-SPL-09", 25, "SJ/GRC/2026/004", "Kontraktor Interior Mandiri"),
    ]

    for tgl, kode, qty, sj, tujuan in contoh_keluar:
        proses_barang_keluar_fifo(conn, tgl, kode, qty, sj, tujuan)


def proses_barang_keluar_fifo(
    conn: sqlite3.Connection,
    tanggal_keluar: str,
    kode_item: str,
    jumlah_keluar: int,
    no_surat_jalan: str,
    tujuan_keterangan: str,
    operator: str = "",
) -> tuple[int, list[dict]]:
    """
    Memproses transaksi barang keluar dengan metode FIFO (First In, First Out).
    Harus dipanggil dalam sebuah transaksi SQLite.
    Mengembalikan (barang_keluar_id, daftar_detail_batch_terpotong).
    Akan melempar ValueError jika stok tidak mencukupi.
    """
    if jumlah_keluar <= 0:
        raise ValueError("Jumlah keluar harus lebih dari 0.")

    cursor = conn.cursor()

    # Pastikan produk ada
    produk = cursor.execute(
        "SELECT kode_item, nama_produk, satuan FROM produk_grc WHERE kode_item = ?",
        (kode_item,),
    ).fetchone()
    if not produk:
        raise ValueError(f"Kode item '{kode_item}' tidak ditemukan di Master Data.")

    # Ambil semua batch yang masih memiliki sisa_stok > 0 urut dari tanggal_masuk terlama
    batches = cursor.execute(
        """
        SELECT id, no_batch, tanggal_masuk, lokasi_blok, sisa_stok
        FROM barang_masuk
        WHERE kode_item = ? AND sisa_stok > 0
        ORDER BY tanggal_masuk ASC, id ASC
        """,
        (kode_item,),
    ).fetchall()

    total_tersedia = sum(b["sisa_stok"] for b in batches)
    if jumlah_keluar > total_tersedia:
        raise ValueError(
            f"Stok tidak mencukupi untuk {produk['kode_item']} ({produk['nama_produk']})! "
            f"Diminta: {jumlah_keluar} {produk['satuan']}, Tersedia: {total_tersedia} {produk['satuan']}."
        )

    # Catat header barang keluar
    cursor.execute(
        """
        INSERT INTO barang_keluar (tanggal_keluar, kode_item, jumlah_keluar, no_surat_jalan, tujuan_keterangan, operator)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (tanggal_keluar, kode_item, jumlah_keluar, no_surat_jalan, tujuan_keterangan, operator),
    )
    barang_keluar_id = cursor.lastrowid

    # Potong stok dari batch tertua ke terbaru
    sisa_kebutuhan = jumlah_keluar
    detail_terpotong = []

    for batch in batches:
        if sisa_kebutuhan <= 0:
            break

        diambil = min(sisa_kebutuhan, batch["sisa_stok"])
        sisa_baru = batch["sisa_stok"] - diambil

        cursor.execute(
            "UPDATE barang_masuk SET sisa_stok = ? WHERE id = ?",
            (sisa_baru, batch["id"]),
        )

        cursor.execute(
            """
            INSERT INTO detail_keluar_fifo (
                barang_keluar_id, barang_masuk_id, no_batch, tanggal_masuk, lokasi_blok, jumlah_diambil
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                barang_keluar_id,
                batch["id"],
                batch["no_batch"],
                batch["tanggal_masuk"],
                batch["lokasi_blok"],
                diambil,
            ),
        )

        detail_terpotong.append(
            {
                "barang_masuk_id": batch["id"],
                "no_batch": batch["no_batch"],
                "tanggal_masuk": batch["tanggal_masuk"],
                "lokasi_blok": batch["lokasi_blok"],
                "jumlah_diambil": diambil,
                "sisa_batch_setelah": sisa_baru,
            }
        )

        sisa_kebutuhan -= diambil

    return barang_keluar_id, detail_terpotong
