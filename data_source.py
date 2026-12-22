"""Lapisan data untuk dashboard admin.

SAAT INI: data contoh (dummy) yang dibuat di memori.
NANTI: ganti isi fungsi-fungsi di bawah (list_divisions, list_rincian) dengan
query ke Turso. Bentuk data yang dikembalikan harus tetap sama, sehingga
app.py dan excel_export.py tidak perlu diubah.

Bentuk data:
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
                "tax": None | 0..5,       # indeks di TAXES
                "tax_amt": int, "jumlah": int}
           ]}
      ],
  }
"""
import copy
import random
import re
from datetime import datetime

MONTHS_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
             "Agustus", "September", "Oktober", "November", "Desember"]
MONTHS_SHORT = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]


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
    """'2026-12-05' -> '5 Des 2026'. Entri lama tanpa tanggal tampil '–'."""
    try:
        d = datetime.strptime(iso, "%Y-%m-%d")
    except (TypeError, ValueError):
        return "–"
    return f"{d.day} {MONTHS_SHORT[d.month - 1]} {d.year}"


def sort_entries(r: dict) -> None:
    """Urutkan entri tiap kode induk berdasarkan tanggal transaksi (terlama di atas).
    Tanggal yang sama tetap berurutan sesuai waktu input; entri tanpa tanggal di paling bawah.
    Nanti di Turso: ORDER BY tanggal, id."""
    for g in r["groups"]:
        g["entries"].sort(key=lambda e: e.get("tanggal") or "9999-99-99")


def rupiah(n: int) -> str:
    return "Rp " + f"{n:,}".replace(",", ".")


# ---------------------------------------------------------------- hitungan
def group_subtotal(g: dict) -> int:
    return sum(e["jumlah"] for e in g["entries"])


def count_entries(r: dict) -> int:
    return sum(len(g["entries"]) for g in r["groups"])


def total_jumlah(r: dict) -> int:
    return sum(group_subtotal(g) for g in r["groups"])


# ---------------------------------------------------------------- daftar kode (dummy)
# Nanti dipindah ke database; "name" tampil di dropdown, "code" masuk ke Excel.
PARENT_CODES = [
    {"code": "5.1.03.01.001.0001.", "name": "Belanja Modal Bangunan Gedung Kantor"},
    {"code": "5.1.03.01.001.0002.", "name": "Belanja Modal Peralatan dan Mesin"},
    {"code": "5.1.03.02.001.0001.", "name": "Belanja Modal Jalan Lingkungan"},
    {"code": "5.1.03.02.001.0002.", "name": "Belanja Modal Jaringan Irigasi"},
]
SUB_CODES = [
    {"code": "5.1.03.01.001.0001.001.", "name": "Belanja Bahan Bangunan"},
    {"code": "5.1.03.01.001.0001.002.", "name": "Belanja Upah Tukang"},
    {"code": "5.1.03.01.001.0001.003.", "name": "Belanja Jasa Konsultan Pengawas"},
    {"code": "5.1.03.01.001.0001.004.", "name": "Belanja Material Listrik"},
    {"code": "5.1.03.01.001.0001.005.", "name": "Belanja Cat dan Pelapis"},
    {"code": "5.1.03.01.001.0001.006.", "name": "Belanja Sewa Peralatan"},
    {"code": "5.1.03.01.001.0001.007.", "name": "Belanja Perizinan dan Administrasi"},
]


# ---------------------------------------------------------------- data contoh
_PARENTS = [
    ("5.1.03.01.001.0001.", "Belanja Modal Bangunan Gedung Kantor"),
    ("5.1.03.01.001.0002.", "Belanja Modal Peralatan dan Mesin"),
    ("5.1.03.02.001.0001.", "Belanja Modal Jalan Lingkungan"),
]
_SUBS = [
    ("5.1.03.01.001.0001.001.", "Belanja Bahan Bangunan"),
    ("5.1.03.01.001.0001.002.", "Belanja Upah Tukang"),
    ("5.1.03.01.001.0001.003.", "Belanja Jasa Konsultan Pengawas"),
    ("5.1.03.01.001.0001.004.", "Belanja Material Listrik"),
    ("5.1.03.01.001.0001.005.", "Belanja Cat dan Pelapis"),
]

# id = nama pengguna untuk masuk (huruf kecil), name = nama divisi yang ditampilkan
_DIVISIONS = [{"id": n.lower(), "name": n}
              for n in ["EGOV", "SANDI", "SEKRETARIAT", "TIK", "PKP", "STATISTIK", "PLIP"]]

# Periode yang ada per divisi (data contoh; PLIP belum mengisi periode terbaru)
_PERIODS_BY_DIVISION = {
    "egov": ["2026-12", "2026-11", "2026-10"],
    "sandi": ["2026-12", "2026-11"],
    "sekretariat": ["2026-12", "2026-11", "2026-10"],
    "tik": ["2026-12", "2026-11", "2026-10"],
    "pkp": ["2026-12", "2026-11"],
    "statistik": ["2026-12", "2026-11", "2026-10"],
    "plip": ["2026-11", "2026-10"],
}


def _make_rincian(division_id: str, period: str) -> dict:
    rnd = random.Random(f"{division_id}-{period}")
    groups = []
    for code, name in rnd.sample(_PARENTS, rnd.randint(1, 3)):
        entries = []
        for sc, sn in rnd.sample(_SUBS, rnd.randint(1, 4)):
            tax = rnd.choice([None, None, 0, 1, 3])
            jumlah = rnd.randint(5, 150) * 100_000
            entries.append({
                "kind": "code", "code": sc, "uraian": sn,
                "tax": tax, "tax_amt": int(jumlah * 0.11) if tax is not None else 0,
                "jumlah": jumlah,
            })
        groups.append({"kind": "code", "code": code, "uraian": name, "entries": entries})
    # Contoh kode "Lainnya" di satu divisi, supaya terlihat merah di Excel
    if division_id == "tik" and period == "2026-12":
        groups[0]["entries"].append({
            "kind": "other", "code": "", "uraian": "Belanja pengadaan genset cadangan",
            "tax": 0, "tax_amt": 2_200_000, "jumlah": 20_000_000,
        })
    tgl = random.Random(f"tgl-{division_id}-{period}")
    for g in groups:
        for e in g["entries"]:
            e["tanggal"] = f"{period}-{tgl.randint(1, 28):02d}"
    r = {"groups": groups}
    sort_entries(r)
    y, m = map(int, period.split("-"))
    updated = datetime(y, m, rnd.randint(5, 17), rnd.randint(8, 16), rnd.choice([0, 15, 30, 45]))
    return {"division_id": division_id, "period": period, "updated_at": updated, "groups": groups}


_DB = {(d, p): _make_rincian(d, p) for d, ps in _PERIODS_BY_DIVISION.items() for p in ps}


# Daftar kode terpisah per divisi: {division_id: {"induk": [...], "sub": [...]}}
# Data contoh: tiap divisi hanya berisi kode yang dipakai di rincian contohnya sendiri.
def _seed_codes(division_id: str) -> dict:
    groups = [g for (d, _), r in _DB.items() if d == division_id for g in r["groups"]]
    parents = {g["code"] for g in groups}
    subs = {e["code"] for g in groups for e in g["entries"]}
    return {"induk": [dict(c) for c in PARENT_CODES if c["code"] in parents],
            "sub": [dict(c) for c in SUB_CODES if c["code"] in subs]}


_CODES = {d["id"]: _seed_codes(d["id"]) for d in _DIVISIONS}


# ---------------------------------------------------------------- antarmuka
def list_divisions() -> list[dict]:
    return list(_DIVISIONS)


def list_rincian() -> list[dict]:
    """Semua rincian (semua divisi, semua periode), terbaru lebih dulu."""
    return sorted(_DB.values(), key=lambda r: (r["period"], r["division_id"]), reverse=True)


def get_rincian(division_id: str, period: str) -> dict | None:
    """Satu rincian (salinan, aman diubah). None bila belum ada."""
    r = _DB.get((division_id, period))
    return copy.deepcopy(r) if r else None


def save_rincian(r: dict) -> None:
    """Simpan rincian utuh (ganti yang lama) dan perbarui waktu ubah.
    Nanti: tulis ke Turso (hapus lalu isi ulang grup dan entri dalam satu transaksi)."""
    r = copy.deepcopy(r)
    sort_entries(r)
    r["updated_at"] = datetime.now()
    _DB[(r["division_id"], r["period"])] = r


def create_rincian(division_id: str, period: str) -> dict:
    """Buat rincian kosong untuk divisi dan periode tertentu."""
    r = {"division_id": division_id, "period": period, "updated_at": datetime.now(), "groups": []}
    _DB[(division_id, period)] = r
    return copy.deepcopy(r)


# ---------------------------------------------------------------- kata sandi yang diganti
# Kata sandi awal tetap di secrets.toml. Kata sandi yang diganti lewat aplikasi disimpan di sini
# (hanya hash, bukan teks asli) dan dipakai menggantikan kata sandi awal.
# Nanti: tabel "kata_sandi" di Turso (nama_pengguna, hash).
_PASSWORDS: dict[str, str] = {}


def get_password(user: str) -> str | None:
    return _PASSWORDS.get(user)


def set_password(user: str, record: str) -> None:
    _PASSWORDS[user] = record


def clear_password(user: str) -> None:
    """Hapus kata sandi yang diganti, sehingga kata sandi awal di secrets.toml berlaku lagi."""
    _PASSWORDS.pop(user, None)


def custom_password_users() -> set:
    return set(_PASSWORDS)


# ---------------------------------------------------------------- daftar kode
def _code_list(division_id: str, kind: str) -> list:
    return _CODES.setdefault(division_id, {"induk": [], "sub": []})[kind]


def list_codes(division_id: str, kind: str) -> list[dict]:
    """Daftar kode ("induk" atau "sub") milik satu divisi (salinan).
    Nanti: SELECT ... WHERE division_id = ? di Turso."""
    return copy.deepcopy(_code_list(division_id, kind))


def add_code(division_id: str, kind: str, code: str, name: str) -> str | None:
    """Tambah kode ke daftar divisi. Mengembalikan pesan galat, atau None bila berhasil.
    Nanti: INSERT ke tabel kode di Turso."""
    code, name = code.strip(), name.strip()
    if not code or not name:
        return "Kode dan uraian wajib diisi."
    lst = _code_list(division_id, kind)
    if any(c["code"] == code for c in lst):
        return "Kode ini sudah ada di daftar."
    lst.append({"code": code, "name": name})
    return None


def delete_code(division_id: str, kind: str, code: str) -> None:
    """Hapus kode dari daftar divisi. Rincian yang sudah memakainya tidak ikut berubah.
    Nanti: DELETE di Turso."""
    lst = _code_list(division_id, kind)
    lst[:] = [c for c in lst if c["code"] != code]


def update_code(division_id: str, kind: str, old_code: str, code: str, name: str) -> str | None:
    """Ubah kode dan/atau uraian. Rincian yang sudah tersimpan tidak ikut berubah.
    Nanti: UPDATE di Turso."""
    code, name = code.strip(), name.strip()
    if not code or not name:
        return "Kode dan uraian wajib diisi."
    lst = _code_list(division_id, kind)
    if code != old_code and any(c["code"] == code for c in lst):
        return "Kode ini sudah ada di daftar."
    for c in lst:
        if c["code"] == old_code:
            c["code"], c["name"] = code, name
            return None
    return "Kode yang diubah tidak ditemukan."