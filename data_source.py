"""Lapisan data: semua data disimpan di database Turso (libSQL).

Pengaturan (di .streamlit/secrets.toml, atau variabel lingkungan dengan nama yang sama):
  TURSO_DATABASE_URL = "libsql://nama-db-akun.turso.io"
  TURSO_AUTH_TOKEN   = "..."
Bila belum diatur, aplikasi memakai file SQLite lokal (rincian_lokal.db) untuk percobaan.
File itu BUKAN tempat penyimpanan tetap saat aplikasi di-hosting (hilang saat server dibuat ulang).

Bentuk data yang dipakai app.py dan excel_export.py:
  division = {"id": "egov", "name": "EGOV"}
  rincian  = {
      "division_id": "egov",
      "period": "2026-12",                # tahun-bulan
      "updated_at": datetime,
      "groups": [                         # satu per kode induk
          {"kind": "code" | "other", "code": "...", "uraian": "...",
           "entries": [
               {"kind": "code" | "other", "code": "...", "uraian": "...",
                "tanggal": "TTTT-BB-HH",  # tanggal transaksi
                "taxes": {0: 110000, 3: 5000},  # {indeks di TAXES: nominal}; kosong = tanpa pajak
                "jumlah": int}
           ]}
      ],
  }
"""
import copy
import hashlib
import json
import os
import re
import secrets
import sqlite3
import threading
import time
from contextlib import closing
from datetime import datetime, timedelta, timezone

import requests

DATA_VERSION = 2   # naikkan bila fungsi di sini berubah cara pakainya; app.py memeriksanya saat mulai

MONTHS_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
             "Agustus", "September", "Oktober", "November", "Desember"]
MONTHS_SHORT = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]

# Bidang: id = nama pengguna untuk masuk (huruf kecil), name = nama yang ditampilkan.
# Untuk menambah bidang, tambahkan di sini lalu buat kata sandinya di secrets.toml.
_DIVISIONS = [{"id": n.lower(), "name": n}
              for n in ["EGOV", "SANDI", "SEKRETARIAT", "TIK", "PKP", "STATISTIK", "PLIP"]]


# ================================================================== waktu
try:
    from zoneinfo import ZoneInfo
    _TZ = ZoneInfo("Asia/Jakarta")
except Exception:  # paket tzdata tidak ada (misalnya di Windows)
    _TZ = timezone(timedelta(hours=7))


def now() -> datetime:
    """Waktu sekarang di WIB (server hosting biasanya memakai UTC)."""
    return datetime.now(_TZ).replace(tzinfo=None)


def period_ok(period) -> bool:
    """True bila berbentuk 'TTTT-BB' (contoh '2026-12')."""
    return isinstance(period, str) and re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period) is not None


def period_label(period: str) -> str:
    if not period_ok(period):
        return str(period) or "(tanpa periode)"
    y, m = period.split("-")
    return f"{MONTHS_ID[int(m) - 1]} {y}"


def format_dt(dt: datetime) -> str:
    return f"{dt.day} {MONTHS_SHORT[dt.month - 1]} {dt.year} {dt:%H:%M}"


def format_date(iso: str | None) -> str:
    """'2026-12-05' -> '5 Des 2026'. Entri tanpa tanggal tampil '–'."""
    try:
        d = datetime.strptime(iso, "%Y-%m-%d")
    except (TypeError, ValueError):
        return "–"
    return f"{d.day} {MONTHS_SHORT[d.month - 1]} {d.year}"


def rupiah(n: int) -> str:
    return "Rp " + f"{n:,}".replace(",", ".")


# ================================================================== hitungan
def group_subtotal(g: dict) -> int:
    return sum(e["jumlah"] for e in g["entries"])


def count_entries(r: dict) -> int:
    return sum(len(g["entries"]) for g in r["groups"])


def total_jumlah(r: dict) -> int:
    return sum(group_subtotal(g) for g in r["groups"])


def sort_entries(r: dict) -> None:
    """Urutkan entri tiap kode induk berdasarkan tanggal transaksi (terlama di atas).
    Tanggal yang sama tetap berurutan sesuai waktu input; entri tanpa tanggal di paling bawah."""
    for g in r["groups"]:
        g["entries"].sort(key=lambda e: e.get("tanggal") or "9999-99-99")


# ================================================================== koneksi database
class _Sqlite:
    """SQLite lokal, untuk percobaan tanpa Turso."""
    name = "lokal"

    def __init__(self, path: str):
        self.path = path

    def query(self, sql: str, args=()) -> list:
        with closing(sqlite3.connect(self.path, timeout=30)) as c:
            return c.execute(sql, args).fetchall()

    def run(self, stmts: list) -> None:
        """Jalankan beberapa perintah sebagai satu transaksi: semua berhasil atau tidak sama sekali."""
        with closing(sqlite3.connect(self.path, timeout=30)) as c:
            with c:   # commit bila berhasil, rollback bila ada galat
                for sql, args in stmts:
                    c.execute(sql, args)


def _enc(v) -> dict:
    if v is None:
        return {"type": "null"}
    if isinstance(v, (bool, int)):
        return {"type": "integer", "value": str(int(v))}
    if isinstance(v, float):
        return {"type": "float", "value": v}
    return {"type": "text", "value": str(v)}


def _dec(cell: dict):
    t = cell.get("type")
    if t == "null":
        return None
    if t == "integer":
        return int(cell["value"])
    if t == "float":
        return float(cell["value"])
    return cell.get("value")


class _Turso:
    """Turso lewat HTTP (protokol Hrana v2). Tidak perlu pustaka tambahan selain requests."""
    name = "turso"

    def __init__(self, url: str, token: str):
        if url.startswith("libsql://"):
            url = "https://" + url[len("libsql://"):]
        self.endpoint = url.rstrip("/") + "/v2/pipeline"
        self.http = requests.Session()
        self.http.headers.update({"Authorization": f"Bearer {token}", "Content-Type": "application/json"})

    def _post(self, requests_: list) -> list:
        resp = self.http.post(self.endpoint, data=json.dumps({"requests": [*requests_, {"type": "close"}]}),
                              timeout=30)
        if resp.status_code == 401:
            raise RuntimeError("Turso menolak token (TURSO_AUTH_TOKEN salah atau kedaluwarsa).")
        resp.raise_for_status()
        results = resp.json()["results"]
        for r in results:
            if r["type"] == "error":
                raise RuntimeError(r["error"]["message"])
        return results

    @staticmethod
    def _stmt(sql, args):
        return {"sql": sql, "args": [_enc(a) for a in args]}

    def query(self, sql: str, args=()) -> list:
        res = self._post([{"type": "execute", "stmt": self._stmt(sql, args)}])
        return [tuple(_dec(c) for c in row) for row in res[0]["response"]["result"]["rows"]]

    def run(self, stmts: list) -> None:
        """Satu transaksi: BEGIN, semua perintah berurutan, COMMIT; ROLLBACK bila ada yang gagal."""
        steps = [{"stmt": {"sql": "BEGIN"}}]
        for i, (sql, args) in enumerate(stmts):
            steps.append({"stmt": self._stmt(sql, args), "condition": {"type": "ok", "step": i}})
        n = len(steps)
        steps.append({"stmt": {"sql": "COMMIT"}, "condition": {"type": "ok", "step": n - 1}})
        steps.append({"stmt": {"sql": "ROLLBACK"},
                      "condition": {"type": "not", "cond": {"type": "ok", "step": n}}})
        res = self._post([{"type": "batch", "batch": {"steps": steps}}])
        result = res[0]["response"]["result"]
        errors = [e for e in result["step_errors"] if e]
        if errors or result["step_results"][n] is None:
            raise RuntimeError(errors[0]["message"] if errors else "Transaksi dibatalkan.")


_SCHEMA = [
    """CREATE TABLE IF NOT EXISTS rincian (
         division_id TEXT NOT NULL, period TEXT NOT NULL, updated_at TEXT NOT NULL,
         PRIMARY KEY (division_id, period))""",
    """CREATE TABLE IF NOT EXISTS groups (
         division_id TEXT NOT NULL, period TEXT NOT NULL, pos INTEGER NOT NULL,
         kind TEXT NOT NULL, code TEXT NOT NULL, uraian TEXT NOT NULL,
         PRIMARY KEY (division_id, period, pos))""",
    """CREATE TABLE IF NOT EXISTS entries (
         division_id TEXT NOT NULL, period TEXT NOT NULL, group_pos INTEGER NOT NULL, pos INTEGER NOT NULL,
         kind TEXT NOT NULL, code TEXT NOT NULL, uraian TEXT NOT NULL, tanggal TEXT,
         tax INTEGER, tax_amt INTEGER NOT NULL, jumlah INTEGER NOT NULL, taxes TEXT,
         PRIMARY KEY (division_id, period, group_pos, pos))""",
    """CREATE TABLE IF NOT EXISTS shared_codes (
         kind TEXT NOT NULL, code TEXT NOT NULL, name TEXT NOT NULL,
         PRIMARY KEY (kind, code))""",
    """CREATE TABLE IF NOT EXISTS passwords (username TEXT PRIMARY KEY, hash TEXT NOT NULL)""",
    """CREATE TABLE IF NOT EXISTS sessions (
         token_hash TEXT PRIMARY KEY, username TEXT NOT NULL, expires_at TEXT NOT NULL)""",
]

_lock = threading.Lock()
_conn = None


def _setting(name: str) -> str | None:
    value = os.environ.get(name)
    if value:
        return value
    try:
        import streamlit as st
        return st.secrets.get(name) or None
    except Exception:  # secrets.toml belum dibuat
        return None


def _migrate_codes(db) -> None:
    """Versi lama menyimpan daftar kode per bidang (tabel "codes" dengan kolom division_id).
    Gabungkan menjadi satu daftar bersama. Bila kode yang sama ada di beberapa bidang, uraian dari
    yang pertama dipakai. Tabel lama dibiarkan dengan nama "codes_lama" sebagai cadangan."""
    if db.query("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'codes'"):
        db.run([("INSERT OR IGNORE INTO shared_codes (kind, code, name) "
                 "SELECT kind, code, name FROM codes ORDER BY rowid", ()),
                ("ALTER TABLE codes RENAME TO codes_lama", ())])


def _migrate_taxes(db) -> None:
    """Versi lama menyimpan satu pajak per entri (kolom tax dan tax_amt). Sekarang satu entri bisa
    punya beberapa pajak, disimpan sebagai JSON di kolom taxes, mis. {"0": 110000, "3": 5000}."""
    cols = [r[0] for r in db.query("SELECT name FROM pragma_table_info('entries')")]
    if "taxes" in cols:
        return
    old = db.query("SELECT division_id, period, group_pos, pos, tax, tax_amt FROM entries "
                   "WHERE tax IS NOT NULL AND tax_amt <> 0")
    db.run([("ALTER TABLE entries ADD COLUMN taxes TEXT", ()),
            *[("UPDATE entries SET taxes = ? WHERE division_id = ? AND period = ? AND group_pos = ? AND pos = ?",
               (json.dumps({str(tax): amt}), d, p, g, pos)) for d, p, g, pos, tax, amt in old]])


def entry_taxes(e: dict) -> dict:
    """{indeks pajak: nominal} untuk satu entri, hanya yang bernilai (juga membaca bentuk lama tax/tax_amt)."""
    if e.get("taxes") is not None:
        return {int(k): int(v) for k, v in sorted(e["taxes"].items(), key=lambda kv: int(kv[0])) if v}
    if e.get("tax") is not None and e.get("tax_amt"):
        return {int(e["tax"]): int(e["tax_amt"])}
    return {}


def _db():
    """Koneksi database (dibuat sekali; tabel dibuat bila belum ada)."""
    global _conn
    if _conn is None:
        with _lock:
            if _conn is None:
                url, token = _setting("TURSO_DATABASE_URL"), _setting("TURSO_AUTH_TOKEN")
                db = _Turso(url, token or "") if url else _Sqlite(
                    os.path.join(os.path.dirname(os.path.abspath(__file__)), "rincian_lokal.db"))
                db.run([(sql, ()) for sql in _SCHEMA])
                _migrate_codes(db)
                _migrate_taxes(db)
                _conn = db
    return _conn


def init() -> None:
    """Sambungkan ke database sekarang (dipanggil saat aplikasi mulai, agar galat langsung terlihat)."""
    _db()


def backend_name() -> str:
    """'turso' atau 'lokal'."""
    return _db().name


# ================================================================== cache
# Streamlit menjalankan ulang skrip pada setiap klik; tanpa cache setiap baris tabel
# akan memanggil database lewat internet. Cache dikosongkan setiap ada perubahan data.
_cache: dict = {}
_CACHE_TTL = 30   # detik; batas basi bila data diubah dari luar aplikasi


def _cached(fn):
    def wrapper(*args):
        key = (fn.__name__, args)
        hit = _cache.get(key)
        if hit and time.monotonic() - hit[0] < _CACHE_TTL:
            return copy.deepcopy(hit[1])
        value = fn(*args)
        _cache[key] = (time.monotonic(), copy.deepcopy(value))
        return value
    wrapper.__name__ = fn.__name__
    wrapper.__doc__ = fn.__doc__
    return wrapper


def _write(stmts: list) -> None:
    try:
        _db().run(stmts)
    finally:
        _cache.clear()


# ================================================================== divisi dan rincian
def list_divisions() -> list[dict]:
    return list(_DIVISIONS)


def _load(where: str = "", args=()) -> list[dict]:
    db = _db()
    rows = db.query(f"SELECT division_id, period, updated_at FROM rincian {where}", args)
    out = {(d, p): {"division_id": d, "period": p, "updated_at": datetime.fromisoformat(u), "groups": []}
           for d, p, u in rows}
    for d, p, pos, kind, code, uraian in db.query(
            f"SELECT division_id, period, pos, kind, code, uraian FROM groups {where} ORDER BY pos", args):
        if (d, p) in out:
            out[(d, p)]["groups"].append({"kind": kind, "code": code, "uraian": uraian, "entries": []})
    for d, p, gpos, kind, code, uraian, tgl, taxes, jumlah in db.query(
            "SELECT division_id, period, group_pos, kind, code, uraian, tanggal, taxes, jumlah "
            f"FROM entries {where} ORDER BY group_pos, pos", args):
        if (d, p) in out and gpos < len(out[(d, p)]["groups"]):
            out[(d, p)]["groups"][gpos]["entries"].append({
                "kind": kind, "code": code, "uraian": uraian, "tanggal": tgl,
                "taxes": {int(k): v for k, v in json.loads(taxes).items()} if taxes else {}, "jumlah": jumlah})
    return list(out.values())


@_cached
def list_rincian() -> list[dict]:
    """Semua rincian (semua divisi, semua periode), terbaru lebih dulu."""
    return sorted(_load(), key=lambda r: (r["period"], r["division_id"]), reverse=True)


@_cached
def get_rincian(division_id: str, period: str) -> dict | None:
    """Satu rincian (salinan, aman diubah). None bila belum ada."""
    found = _load("WHERE division_id = ? AND period = ?", (division_id, period))
    return found[0] if found else None


def save_rincian(r: dict) -> None:
    """Simpan rincian utuh (ganti yang lama) dan perbarui waktu ubah, dalam satu transaksi."""
    r = copy.deepcopy(r)
    sort_entries(r)
    d, p = r["division_id"], r["period"]
    stmts = [("DELETE FROM entries WHERE division_id = ? AND period = ?", (d, p)),
             ("DELETE FROM groups WHERE division_id = ? AND period = ?", (d, p)),
             ("INSERT OR REPLACE INTO rincian (division_id, period, updated_at) VALUES (?, ?, ?)",
              (d, p, now().isoformat(timespec="seconds")))]
    for gi, g in enumerate(r["groups"]):
        stmts.append(("INSERT INTO groups (division_id, period, pos, kind, code, uraian) VALUES (?, ?, ?, ?, ?, ?)",
                      (d, p, gi, g["kind"], g["code"], g["uraian"])))
        for ei, e in enumerate(g["entries"]):
            stmts.append(("INSERT INTO entries (division_id, period, group_pos, pos, kind, code, uraian, tanggal, "
                          "tax, tax_amt, jumlah, taxes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                          (d, p, gi, ei, e["kind"], e["code"], e["uraian"], e.get("tanggal"),
                           None, 0, e["jumlah"],   # kolom tax/tax_amt lama tidak dipakai lagi
                           json.dumps({str(k): v for k, v in entry_taxes(e).items()}) or None)))
    _write(stmts)


def create_rincian(division_id: str, period: str) -> dict:
    """Buat rincian kosong untuk divisi dan periode tertentu (bila sudah ada, dibiarkan)."""
    _write([("INSERT OR IGNORE INTO rincian (division_id, period, updated_at) VALUES (?, ?, ?)",
             (division_id, period, now().isoformat(timespec="seconds")))])
    return get_rincian(division_id, period)


@_cached
def previous_uraian(division_id: str, limit: int = 300) -> dict:
    """Uraian yang pernah dipakai satu divisi (semua periode), tanpa kembar, terbaru lebih dulu.
    Hasil: {uraian: tanggal terakhir dipakai}. Hanya membaca entri divisi itu."""
    rows = _db().query(
        "SELECT TRIM(uraian), MAX(COALESCE(tanggal, period || '-00')) AS t FROM entries "
        "WHERE division_id = ? AND TRIM(uraian) <> '' GROUP BY TRIM(uraian) ORDER BY t DESC LIMIT ?",
        (division_id, limit * 2))
    out, seen = {}, set()
    for text, tgl in rows:
        if text.casefold() not in seen:   # "Rapat" dan "rapat" dianggap sama
            seen.add(text.casefold())
            out[text] = tgl
        if len(out) >= limit:
            break
    return out


# ================================================================== daftar kode (dipakai bersama semua bidang)
@_cached
def list_codes(kind: str) -> list[dict]:
    """Daftar kode ("induk" atau "sub"), urut sesuai waktu ditambahkan."""
    rows = _db().query("SELECT code, name FROM shared_codes WHERE kind = ? ORDER BY rowid", (kind,))
    return [{"code": c, "name": n} for c, n in rows]


def _exists(kind: str, code: str) -> bool:
    return bool(_db().query("SELECT 1 FROM shared_codes WHERE kind = ? AND code = ?", (kind, code)))


def add_code(kind: str, code: str, name: str) -> str | None:
    """Tambah kode ke daftar bersama. Mengembalikan pesan galat, atau None bila berhasil."""
    code, name = code.strip(), name.strip()
    if not code or not name:
        return "Kode dan uraian wajib diisi."
    if _exists(kind, code):
        return "Kode ini sudah ada di daftar."
    try:
        _write([("INSERT INTO shared_codes (kind, code, name) VALUES (?, ?, ?)", (kind, code, name))])
    except Exception:   # kode yang sama baru saja ditambahkan orang lain
        return "Kode ini sudah ada di daftar."
    return None


def delete_code(kind: str, code: str) -> None:
    """Hapus kode dari daftar bersama. Rincian yang sudah memakainya tidak ikut berubah."""
    _write([("DELETE FROM shared_codes WHERE kind = ? AND code = ?", (kind, code))])


def update_code(kind: str, old_code: str, code: str, name: str) -> str | None:
    """Ubah kode dan/atau uraian. Rincian yang sudah tersimpan tidak ikut berubah."""
    code, name = code.strip(), name.strip()
    if not code or not name:
        return "Kode dan uraian wajib diisi."
    if code != old_code and _exists(kind, code):
        return "Kode ini sudah ada di daftar."
    if not _exists(kind, old_code):
        return "Kode yang diubah tidak ditemukan."
    _write([("UPDATE shared_codes SET code = ?, name = ? WHERE kind = ? AND code = ?",
             (code, name, kind, old_code))])
    return None


# ================================================================== sesi masuk ("tetap masuk")
# Browser menyimpan token acak di cookie; di database hanya disimpan hash-nya.
def _token_hash(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


def create_session(user: str, days: int = 7) -> str:
    """Buat sesi baru untuk satu pengguna dan kembalikan token-nya (untuk cookie)."""
    token = secrets.token_urlsafe(32)
    t = now()
    _db().run([("DELETE FROM sessions WHERE expires_at < ?", (t.isoformat(timespec="seconds"),)),
               ("INSERT INTO sessions (token_hash, username, expires_at) VALUES (?, ?, ?)",
                (_token_hash(token), user, (t + timedelta(days=days)).isoformat(timespec="seconds")))])
    return token


def get_session_user(token: str) -> str | None:
    """Nama pengguna pemilik token, atau None bila token tidak dikenal atau sudah kedaluwarsa."""
    if not token:
        return None
    rows = _db().query("SELECT username, expires_at FROM sessions WHERE token_hash = ?", (_token_hash(token),))
    if rows and datetime.fromisoformat(rows[0][1]) > now():
        return rows[0][0]
    return None


def delete_session(token: str) -> None:
    _db().run([("DELETE FROM sessions WHERE token_hash = ?", (_token_hash(token),))])


def delete_user_sessions(user: str, keep_token: str | None = None) -> None:
    """Keluarkan pengguna dari semua perangkat (kecuali sesi keep_token)."""
    keep = _token_hash(keep_token) if keep_token else ""
    _db().run([("DELETE FROM sessions WHERE username = ? AND token_hash <> ?", (user, keep))])


# ================================================================== kata sandi yang diganti
# Kata sandi awal tetap di secrets.toml. Yang diganti lewat aplikasi disimpan di sini
# (hanya hash, bukan teks asli) dan dipakai menggantikan kata sandi awal.
@_cached
def get_password(user: str) -> str | None:
    rows = _db().query("SELECT hash FROM passwords WHERE username = ?", (user,))
    return rows[0][0] if rows else None


def set_password(user: str, record: str) -> None:
    _write([("INSERT OR REPLACE INTO passwords (username, hash) VALUES (?, ?)", (user, record))])


def clear_password(user: str) -> None:
    """Hapus kata sandi yang diganti, sehingga kata sandi awal di secrets.toml berlaku lagi."""
    _write([("DELETE FROM passwords WHERE username = ?", (user,))])


@_cached
def custom_password_users() -> set:
    return {u for (u,) in _db().query("SELECT username FROM passwords")}