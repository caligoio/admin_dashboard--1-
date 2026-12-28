"""Rincian pengeluaran: tiap divisi punya akun, rincian, dan daftar kode sendiri.
Admin memantau, mengubah, mengunduh, dan mengelola kode semua divisi.

Jalankan:  streamlit run app.py
"""
import calendar
import hashlib
import hmac
import os
from datetime import date, datetime

import streamlit as st

import data_source as ds
from excel_export import TAXES, build_combined_bytes, build_workbook_bytes

st.set_page_config(page_title="Dashboard Admin Rincian", page_icon="📊", layout="wide")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
OTHER_LABEL = "Lainnya (kode belum ada di daftar)"
OTHER = "__lainnya__"      # nilai dropdown untuk "Lainnya"
TAX_NONE = "Tanpa pajak"


# ================================================================== tampilan
# Ukuran huruf dasar (bawaan Streamlit: 16). Divisi lebih besar karena pemakainya mungkin kurang nyaman dengan teknologi.
FONT_SIZE_ADMIN = 15
FONT_SIZE_DIVISI = 15   # dipakai juga di halaman masuk


def apply_style(role: str | None = None):
    """Huruf dan tombol lebih besar, agar mudah dibaca dan diklik."""
    st.markdown(f"""<style>
    html {{ font-size: {FONT_SIZE_ADMIN if role == "admin" else FONT_SIZE_DIVISI}px; }}
    [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p {{
        font-size: 1rem; opacity: 1; }}
    [data-testid="stMainBlockContainer"] {{ padding-left: 2rem; padding-right: 2rem; }}
    [data-testid="stMetricValue"], [data-testid="stMetricValue"] * {{
        font-size: 1.6rem; white-space: normal; overflow: visible; }}
    .stButton button *, .stDownloadButton button *, [data-testid="stPopover"] button p {{
        white-space: normal; overflow: visible; }}
    [data-testid="stTab"] p {{ font-size: 1.1rem; }}
    [data-testid="stWidgetLabel"] p {{ font-size: 1rem; }}
    .stButton button, .stDownloadButton button, .stFormSubmitButton button,
    [data-testid="stPopover"] button {{ min-height: 2.8rem; padding-left: .5rem; padding-right: .5rem; }}
    .stButton button p, .stDownloadButton button p, .stFormSubmitButton button p,
    [data-testid="stPopover"] button p {{ font-size: 1rem; word-break: keep-all; }}
    [data-testid="stTable"] table, [data-testid="stTable"] th, [data-testid="stTable"] td {{ font-size: 1rem; }}
    [data-testid="stTable"] table {{ border-collapse: collapse; border: 1px solid #000; }}
    [data-testid="stTable"] th, [data-testid="stTable"] td {{ border: 1px solid #000 !important; }}
    [data-testid="stTable"] thead th, [data-testid="stTable"] thead th * {{
        color: #000 !important; font-weight: 700 !important; }}
    [data-testid="stDialog"] {{ background: rgba(0, 0, 0, .5) !important; }}
    [class*="st-key-navsub-"] {{ padding-left: 1.4rem; }}
    hr.sekat {{ border: 0; border-top: 3px solid #000; margin: 1.2rem 0; opacity: 1; }}
    [class*="st-key-kode-"] summary p {{ font-size: 1.4rem; font-weight: 700; }}
    [data-testid="stTable"] tbody tr:nth-child(even) {{ background: rgba(64,128,200,.16); }}
    </style>""", unsafe_allow_html=True)


def group_divider():
    """Garis pemisah antar kode induk."""
    st.markdown('<hr class="sekat">', unsafe_allow_html=True)


def stripe_rows(prefix: str, count: int):
    """Warna selang-seling untuk baris st.container(key=f"{prefix}-{i}")."""
    css = f"[class*='st-key-{prefix}-'] {{ padding: .4rem .6rem; border-radius: 8px; }}"
    odd = ", ".join(f".st-key-{prefix}-{i}" for i in range(1, count, 2))
    if odd:
        css += odd + " { background: rgba(64,128,200,.16); }"
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)


# ================================================================== login (satu akun per divisi + admin)
ADMIN_USER = "admin"


def secret(name: str):
    try:
        return st.secrets.get(name)
    except Exception:  # file secrets belum dibuat
        return None


PBKDF2_ROUNDS = 200_000
PASSWORD_MIN = 8


def hash_password(password: str) -> str:
    """Hash berkegaram; yang disimpan hanya hash, tidak pernah kata sandi aslinya."""
    salt = os.urandom(16)
    h = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, PBKDF2_ROUNDS)
    return f"pbkdf2${PBKDF2_ROUNDS}${salt.hex()}${h.hex()}"


def check_hash(password: str, record: str) -> bool:
    try:
        _, rounds, salt, h = record.split("$")
        test = hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt), int(rounds))
        return hmac.compare_digest(test, bytes.fromhex(h))
    except ValueError:
        return False


def password_setup():
    """(kata sandi awal dari secrets.toml per nama pengguna, apakah mode pengembangan)."""
    divisions = {d["id"] for d in ds.list_divisions()}
    passwords = {k: v for k, v in dict(secret("DIVISION_PASSWORDS") or {}).items() if k in divisions}
    passwords[ADMIN_USER] = secret("ADMIN_PASSWORD")
    # DIVISION_PASSWORD (format lama) tidak dipakai lagi, tetapi keberadaannya berarti bukan mode coba
    dev = not any(passwords.values()) and not secret("DIVISION_PASSWORD")
    return passwords, dev


def password_ok(user: str, entered: str, passwords: dict) -> bool:
    """Kata sandi yang sudah diganti (hash) didahulukan; kalau belum pernah diganti, pakai secrets.toml."""
    record = ds.get_password(user)
    if record:
        return check_hash(entered, record)
    expected = passwords.get(user)
    return bool(expected) and hmac.compare_digest(entered.encode(), str(expected).encode())


SESSION_COOKIE = "rincian_sesi"
SESSION_DAYS = 7


def cookie_script(token: str | None):
    """Simpan (atau hapus, bila token None) cookie sesi di browser. Streamlit hanya bisa membaca cookie,
    jadi ditulis lewat sedikit JavaScript."""
    value = f"{SESSION_COOKIE}={token or ''}; Max-Age={SESSION_DAYS * 86400 if token else 0}; Path=/; SameSite=Lax"
    js = f"""<script>
    (function () {{   // dibungkus fungsi: skrip ini bisa berjalan berkali-kali di halaman yang sama
      function put(w) {{
        try {{ w.document.cookie = "{value}" + (w.location.protocol === 'https:' ? '; Secure' : ''); }} catch (e) {{}}
      }}
      put(window);   // skrip st.html berjalan di halaman aplikasi sendiri
      // Versi Streamlit lama memakai iframe yang tidak boleh menulis cookie; lewat halaman induknya.
      // (Bila halaman induk berasal dari alamat lain, browser menolak dan itu diabaikan.)
      if (window.parent && window.parent !== window) put(window.parent);
    }})();
    </script>"""
    # Kunci acak: setiap pemanggilan menjadi elemen baru, sehingga skripnya pasti dijalankan lagi
    # (kalau elemen lama dipakai ulang, Streamlit tidak menjalankan skrip yang baru).
    try:
        with st.container(key=f"cookie-{os.urandom(4).hex()}"):
            st.html(js, unsafe_allow_javascript=True)
    except TypeError:   # Streamlit versi lama
        import streamlit.components.v1 as components
        components.html(js, height=0)


def start_session(user: str):
    ss = st.session_state
    ss["role"] = "admin" if user == ADMIN_USER else "divisi"
    if user != ADMIN_USER:
        ss["div_id"] = user


def require_login() -> bool:
    ss = st.session_state
    if ss.get("role"):
        return True
    # Sudah pernah masuk dan cookie-nya masih berlaku? Masuk otomatis.
    token = st.context.cookies.get(SESSION_COOKIE)
    user = ds.get_session_user(token) if isinstance(token, str) and token else None
    if user and (user == ADMIN_USER or user in {d["id"] for d in ds.list_divisions()}):
        start_session(user)
        ss["session_token"] = token
        return True
    if ss.pop("clear_cookie", False):
        cookie_script(None)
    divisions = {d["id"]: d["name"] for d in ds.list_divisions()}
    passwords, dev = password_setup()

    st.title("Masuk")
    if dev:
        st.warning("Mode pengembangan: kata sandi belum diatur di .streamlit/secrets.toml, jadi kata sandi "
                   "tidak diperiksa. Nama pengguna: " + ", ".join([ADMIN_USER, *divisions]) + ".")
    if ds.backend_name() == "lokal":
        st.warning("Database Turso belum diatur, jadi data disimpan di file lokal sementara. "
                   "Data ini bisa hilang saat aplikasi dipasang ulang.")
    with st.form("login"):
        user = st.text_input("Nama pengguna").strip().lower()
        entered = st.text_input("Kata sandi", type="password")
        ok = st.form_submit_button("Masuk", type="primary")
    if ok:
        known = user == ADMIN_USER or user in divisions
        if known and (dev or password_ok(user, entered, passwords)):
            start_session(user)
            ss["session_token"] = ss["set_cookie"] = ds.create_session(user, SESSION_DAYS)
            st.rerun()
        else:
            st.error("Nama pengguna atau kata sandi salah.")
    return False


@st.dialog("Atur ulang kata sandi?")
def reset_password_dialog(user: str, name: str):
    st.write(f"Kata sandi **{name}** akan kembali ke kata sandi awal yang diberikan admin (di secrets.toml).")
    b1, b2 = st.columns(2)
    if b1.button("Ya, atur ulang", type="primary", width="stretch"):
        ds.clear_password(user)
        ds.delete_user_sessions(user)   # keluarkan dari semua perangkat
        st.toast("Kata sandi dikembalikan ke kata sandi awal.")
        st.rerun()
    if b2.button("Batal", width="stretch"):
        st.rerun()


def password_page(user: str):
    ss = st.session_state
    n = ss.get("pw_n", 0)   # naik setiap kali berhasil, supaya kolom tampil kosong lagi
    st.title("Ganti Kata Sandi")
    st.caption(f"Kata sandi baru minimal {PASSWORD_MIN} karakter dan dipakai mulai masuk berikutnya.")
    if ss.pop("pw_done", False):
        st.success("Kata sandi berhasil diganti.")
    with st.form("pw_form"):
        old = st.text_input("Kata sandi saat ini", type="password", key=f"pw_old_{n}")
        new = st.text_input("Kata sandi baru", type="password", key=f"pw_new_{n}")
        again = st.text_input("Ulangi kata sandi baru", type="password", key=f"pw_again_{n}")
        save = st.form_submit_button("Simpan kata sandi baru", type="primary")
    if save:
        passwords, _ = password_setup()
        if not password_ok(user, old, passwords):
            st.error("Kata sandi saat ini salah.")
        elif len(new) < PASSWORD_MIN:
            st.error(f"Kata sandi baru minimal {PASSWORD_MIN} karakter.")
        elif new != again:
            st.error("Kata sandi baru dan ulangannya tidak sama.")
        elif new == old:
            st.error("Kata sandi baru harus berbeda dari yang lama.")
        else:
            ds.set_password(user, hash_password(new))
            ds.delete_user_sessions(user, keep_token=ss.get("session_token"))   # perangkat lain harus masuk lagi
            ss["pw_n"] = n + 1
            ss["pw_done"] = True
            st.rerun()

    if user == ADMIN_USER:
        st.divider()
        st.subheader("Atur ulang kata sandi divisi")
        st.write("Bila divisi lupa kata sandinya, kembalikan ke kata sandi awal yang tertulis di secrets.toml.")
        custom = ds.custom_password_users()
        for d in ds.list_divisions():
            c1, c2, c3 = st.columns([1.5, 2, 1.5], vertical_alignment="center")
            c1.write(f"**{d['name']}**")
            if d["id"] in custom:
                c2.write("Sudah diganti")
                if c3.button("Atur ulang", key=f"pwreset-{d['id']}", width="stretch"):
                    reset_password_dialog(d["id"], d["name"])
            else:
                c2.write("Kata sandi awal")


def logout():
    ss = st.session_state
    if ss.get("session_token"):
        ds.delete_session(ss["session_token"])
    ss.clear()   # jangan sisakan apa pun untuk akun berikutnya
    ss["clear_cookie"] = True


# ================================================================== cache file Excel
@st.cache_data(show_spinner=False)
def excel_bytes(rincian: dict) -> bytes:
    return build_workbook_bytes(rincian)


@st.cache_data(show_spinner=False)
def combined_bytes(sheets: list) -> bytes:
    return build_combined_bytes(sheets)


def file_name(r: dict) -> str:
    return f"rincian-{r['division_id']}-{r['period']}.xlsx"


# ================================================================== bantu
def code_options(codes: list, current_code: str | None = None):
    """Pilihan dropdown: nilai = kode, tampilan = "kode | uraian" (bisa dicari lewat keduanya).
    Kode lama yang sudah dihapus tetap bisa dipilih pada entri yang memakainya."""
    labels = {c["code"]: f"{c['code']}  |  {c['name']}" for c in sorted(codes, key=lambda c: c["code"])}
    if current_code and current_code not in labels:
        labels[current_code] = f"{current_code} (dihapus)"
    labels[OTHER] = OTHER_LABEL
    return list(labels), labels


def autofill_uraian(division_id: str, kind: str, prefix: str):
    """Isi uraian dari kode terpilih, kecuali sudah diketik sendiri."""
    ss = st.session_state
    chosen = ss[f"{prefix}_code"]
    name = next((c["name"] for c in ds.list_codes(division_id, kind) if c["code"] == chosen), "")
    if not ss[f"{prefix}_uraian"].strip() or ss[f"{prefix}_uraian"] == ss[f"{prefix}_auto"]:
        ss[f"{prefix}_uraian"] = name
        ss[f"{prefix}_auto"] = name


def copy_uraian():
    """Isi kolom uraian dengan uraian lama yang dipilih (masih bisa diubah)."""
    ss = st.session_state
    if ss.get("ed_copy"):
        ss.ed_uraian = ss.ed_copy
        ss.ed_auto = ""   # jangan ditimpa lagi saat kode diganti
    ss.ed_copy = None     # kosongkan pilihan agar bisa memilih lagi


def code_select(title: str, division_id: str, kind: str, prefix: str):
    codes = ds.list_codes(division_id, kind)
    options, labels = code_options(codes, st.session_state.get(f"{prefix}_cur_code"))
    if not codes:
        st.info("Daftar kode masih kosong. Tambahkan lewat menu Daftar Kode, atau pilih “Lainnya”.")
    st.selectbox(title, options, index=None, key=f"{prefix}_code", format_func=labels.get,
                 placeholder="Ketik kode atau uraian…",
                 on_change=autofill_uraian, args=(division_id, kind, prefix))
    chosen = st.session_state.get(f"{prefix}_code")
    if chosen and chosen != OTHER:
        st.caption(labels[chosen])   # tampilkan utuh, kalau-kalau terpotong di kotak pilihan


def group_title(g: dict, division_id: str) -> str:
    code = "Lainnya (kode dikosongkan)" if g["kind"] == "other" else code_text(g, ds.list_codes(division_id, "induk"))
    return f"{code}  -  {g['uraian']}"


def swap(lst: list, i: int, d: int) -> bool:
    j = i + d
    if 0 <= j < len(lst):
        lst[i], lst[j] = lst[j], lst[i]
        return True
    return False


def code_text(item: dict, codes: list) -> str:
    """Teks kode untuk ditampilkan. Kode yang sudah tidak ada di daftar diberi tanda merah."""
    if item["kind"] == "other":
        return "Lainnya (kode dikosongkan)"
    if any(c["code"] == item["code"] for c in codes):
        return item["code"]
    return f":red[{item['code']} **(dihapus)**]"


# ================================================================== popup: kode induk
def init_group_state(g: dict | None = None):
    ss = st.session_state
    ss.gd_code = None if g is None else (OTHER if g["kind"] == "other" else g["code"])
    ss.gd_uraian = g["uraian"] if g else ""
    ss.gd_auto = ""
    ss.gd_cur_code = g["code"] if g and g["kind"] == "code" else None


@st.dialog("Kode induk", width="large")
def group_dialog(division_id: str, period: str, gi: int | None):
    ss = st.session_state
    code_select("Kode Induk", division_id, "induk", "gd")
    st.text_area("Uraian Kode Induk", key="gd_uraian",
                 help="Terisi otomatis setelah memilih kode, dan masih bisa diubah.")
    b1, b2, b3 = st.columns(3)
    save = b1.button("Simpan", type="primary", width="stretch")
    save_more = b2.button("Simpan & tambah entri", width="stretch") if gi is None else False
    if b3.button("Batal", width="stretch"):
        st.rerun()

    if save or save_more:
        errs = []
        if ss.gd_code is None:
            errs.append("Pilih kode induk (atau “Lainnya”).")
        if not ss.gd_uraian.strip():
            errs.append("Uraian kode induk masih kosong.")
        if errs:
            st.error("Periksa kembali:\n\n" + "\n".join(f"- {e}" for e in errs))
            return
        r = ds.get_rincian(division_id, period)
        data = {"kind": "other" if ss.gd_code == OTHER else "code",
                "code": "" if ss.gd_code == OTHER else ss.gd_code,
                "uraian": ss.gd_uraian.strip()}
        if gi is None:
            r["groups"].append({**data, "entries": []})
            new_gi = len(r["groups"]) - 1
        else:
            r["groups"][gi].update(data)
            new_gi = gi
        ds.save_rincian(r)
        st.toast("Kode induk tersimpan.")
        if save_more:
            init_entry_state(period, None)
            ss["reopen"] = ("entry", new_gi)
        st.rerun()


# ================================================================== popup: entri
def period_bounds(period: str):
    """Hari pertama dan terakhir bulan rincian."""
    if not ds.period_ok(period):
        return ds.now().date(), ds.now().date()
    y, m = map(int, period.split("-"))
    return date(y, m, 1), date(y, m, calendar.monthrange(y, m)[1])


def default_date(period: str) -> date:
    """Hari ini bila masih dalam bulan rincian; kalau tidak, hari terdekat di bulan itu."""
    lo, hi = period_bounds(period)
    return min(max(ds.now().date(), lo), hi)


def init_entry_state(period: str, e: dict | None = None, keep_date: date | None = None):
    ss = st.session_state
    if e and e.get("tanggal"):
        ss.ed_tanggal = date.fromisoformat(e["tanggal"])
    else:
        ss.ed_tanggal = keep_date or default_date(period)
    ss.ed_code = None if e is None else (OTHER if e["kind"] == "other" else e["code"])
    ss.ed_uraian = e["uraian"] if e else ""
    ss.ed_auto = ""
    ss.ed_copy = None
    ss.ed_tax = TAXES[e["tax"]] if e and e["tax"] is not None else TAX_NONE
    ss.ed_taxamt = int(e["tax_amt"]) if e else 0
    ss.ed_jumlah = int(e["jumlah"]) if e else 0
    ss.ed_cur_code = e["code"] if e and e["kind"] == "code" else None


@st.dialog("Entri", width="large")
def entry_dialog(division_id: str, period: str, gi: int, ei: int | None):
    ss = st.session_state
    lo, hi = period_bounds(period)
    lo, hi = min(lo, ss.ed_tanggal), max(hi, ss.ed_tanggal)   # jangan sampai tanggal lama keluar dari batas
    st.columns([1, 2])[0].date_input("Tanggal Transaksi", key="ed_tanggal", min_value=lo, max_value=hi,
                                     format="DD/MM/YYYY")
    code_select("Kode Sub Kegiatan", division_id, "sub", "ed")
    old = ds.previous_uraian(division_id)
    if old:
        st.selectbox("Salin uraian dari entri sebelumnya (boleh dilewati)", list(old), index=None,
                     key="ed_copy", on_change=copy_uraian, placeholder="Ketik beberapa kata untuk mencari…",
                     format_func=lambda t: f"{t}   ({ds.format_date(old[t])})",
                     help="Pilih uraian lama, lalu ubah bagian yang berbeda di kolom di bawah.")
    st.text_area("Uraian Pengeluaran", key="ed_uraian",
                 help="Terisi otomatis setelah memilih kode, dan masih bisa diubah.")
    c1, c2, c3 = st.columns(3)
    c1.selectbox("Pajak", [TAX_NONE] + TAXES, key="ed_tax")
    c2.number_input("Nominal Pajak (Rp)", min_value=0, step=1000, format="%d", key="ed_taxamt")
    c3.number_input("Jumlah (Rp)", min_value=0, step=1000, format="%d", key="ed_jumlah",
                    help="Sebelum pajak")
    b1, b2, b3 = st.columns(3)
    save = b1.button("Simpan", type="primary", width="stretch")
    save_more = b2.button("Simpan & tambah lagi", width="stretch") if ei is None else False
    if b3.button("Batal", width="stretch"):
        st.rerun()

    if save or save_more:
        errs = []
        if ss.ed_code is None:
            errs.append("Pilih kode sub kegiatan (atau “Lainnya”).")
        if not ss.ed_uraian.strip():
            errs.append("Uraian pengeluaran masih kosong.")
        if ss.ed_jumlah <= 0:
            errs.append("Jumlah belum diisi.")
        if ss.ed_taxamt and ss.ed_tax == TAX_NONE:
            errs.append("Nominal pajak diisi, tetapi jenis pajak belum dipilih.")
        if ss.ed_tax != TAX_NONE and not ss.ed_taxamt:
            errs.append("Jenis pajak dipilih, tetapi nominal pajak belum diisi.")
        if errs:
            st.error("Periksa kembali:\n\n" + "\n".join(f"- {e}" for e in errs))
            return
        has_tax = ss.ed_tax != TAX_NONE
        entry = {"kind": "other" if ss.ed_code == OTHER else "code",
                 "code": "" if ss.ed_code == OTHER else ss.ed_code,
                 "uraian": ss.ed_uraian.strip(),
                 "tanggal": ss.ed_tanggal.isoformat(),
                 "tax": TAXES.index(ss.ed_tax) if has_tax else None,
                 "tax_amt": int(ss.ed_taxamt) if has_tax else 0,
                 "jumlah": int(ss.ed_jumlah)}
        r = ds.get_rincian(division_id, period)
        if ei is None:
            r["groups"][gi]["entries"].append(entry)
        else:
            r["groups"][gi]["entries"][ei] = entry
        ds.save_rincian(r)
        st.toast("Entri tersimpan.")
        if save_more:
            init_entry_state(period, None, keep_date=ss.ed_tanggal)   # tanggal terakhir dipakai lagi
            ss["reopen"] = ("entry", gi)
        st.rerun()


# ================================================================== halaman ubah rincian
def edit_view(division_id: str, period: str, div_name: str):
    """Tampilan admin: ubah rincian satu divisi dari dashboard."""
    ss = st.session_state
    r = ds.get_rincian(division_id, period)
    if r is None:
        st.error("Rincian tidak ditemukan.")
        ss.pop("edit_target", None)
        return

    if st.button("← Kembali ke dashboard"):
        ss.pop("edit_target", None)
        st.rerun()

    st.title(f"Ubah rincian: {div_name}")
    st.caption(f"Periode {ds.period_label(period)}. Perubahan langsung tersimpan. "
               f"Terakhir diperbarui {ds.format_dt(r['updated_at'])}.")
    edit_body(division_id, period, r)


def edit_body(division_id: str, period: str, r: dict):
    """Isi halaman ubah rincian (kode induk, entri, popup). Dipakai oleh admin dan divisi."""
    ss = st.session_state

    top1, top2, top3 = st.columns([1.2, 1.6, 1.2], vertical_alignment="bottom")
    if top1.button("+ Tambah kode induk", type="primary", width="stretch"):
        init_group_state(None)
        group_dialog(division_id, period, None)
    top2.metric("Total Jumlah", ds.rupiah(ds.total_jumlah(r)))
    top3.download_button("Unduh Excel", data=excel_bytes(r) if r["groups"] else b"",
                         file_name=file_name(r), mime=XLSX_MIME, width="stretch",
                         disabled=not r["groups"], key=f"body-dl-{division_id}-{period}")

    if not r["groups"]:
        st.info("Belum ada kode induk. Klik “+ Tambah kode induk” untuk mulai.")

    no = 0
    for gi, g in enumerate(r["groups"]):
        n = len(g["entries"])
        if gi > 0:
            group_divider()
        with st.container(key=f"kode-{gi}").expander(group_title(g, division_id), expanded=True):
            st.caption(f"{n} entri, subtotal {ds.rupiah(ds.group_subtotal(g))}")

            a = st.columns([1.3, 1, 0.6, 0.6, 1])
            if a[0].button("+ Tambah entri", key=f"add-{gi}", type="primary", width="stretch"):
                init_entry_state(period, None)
                entry_dialog(division_id, period, gi, None)
            if a[1].button("Ubah kode induk", key=f"gedit-{gi}", width="stretch"):
                init_group_state(g)
                group_dialog(division_id, period, gi)
            if a[2].button("↑", key=f"gup-{gi}", disabled=gi == 0, width="stretch",
                           help="Naikkan kode induk"):
                swap(r["groups"], gi, -1)
                ds.save_rincian(r)
                st.rerun()
            if a[3].button("↓", key=f"gdn-{gi}", disabled=gi == len(r["groups"]) - 1, width="stretch",
                           help="Turunkan kode induk"):
                swap(r["groups"], gi, 1)
                ds.save_rincian(r)
                st.rerun()
            with a[4].popover("Hapus kode induk", width="stretch"):
                st.write(f"Hapus kode induk ini beserta {n} entri di dalamnya?")
                if st.button("Ya, hapus", key=f"gdel-{gi}", type="primary"):
                    r["groups"].pop(gi)
                    ds.save_rincian(r)
                    st.rerun()

            if n == 0:
                st.caption("Belum ada entri di kode induk ini.")
                continue

            widths = [0.65, 1.6, 2.1, 2.4, 1.6, 1.7, 1.4]
            hdr = st.columns(widths)
            for c, t in zip(hdr, ["No.", "Tanggal", "Kode Sub Kegiatan", "Uraian Pengeluaran", "Pajak", "Jumlah", ""]):
                if t:
                    c.markdown(f"**{t}**")

            stripe_rows(f"entry-{gi}", n)
            for ei, e in enumerate(g["entries"]):
                no += 1
                row = st.container(key=f"entry-{gi}-{ei}").columns(widths)
                row[0].write(str(no))
                row[1].write(ds.format_date(e.get("tanggal")))
                row[2].markdown(code_text(e, ds.list_codes(division_id, "sub")))
                row[3].write(e["uraian"])
                row[4].write(f"{TAXES[e['tax']]}: {ds.rupiah(e['tax_amt'])}" if e["tax"] is not None else "–")
                row[5].write(ds.rupiah(e["jumlah"]))
                if row[6].button("Ubah", key=f"eedit-{gi}-{ei}", width="stretch"):
                    init_entry_state(period, e)
                    entry_dialog(division_id, period, gi, ei)
                with row[6].popover("Hapus", width="stretch"):
                    st.write("Hapus entri ini?")
                    if st.button("Ya, hapus", key=f"edel-{gi}-{ei}", type="primary"):
                        g["entries"].pop(ei)
                        ds.save_rincian(r)
                        st.rerun()

    # Buka kembali popup entri setelah "Simpan & tambah lagi" / "Simpan & tambah entri"
    pending = ss.pop("reopen", None)
    if pending and pending[0] == "entry" and pending[1] < len(r["groups"]):
        entry_dialog(division_id, period, pending[1], None)


# ================================================================== sisi divisi
def current_period() -> str:
    now = ds.now()
    return f"{now.year}-{now.month:02d}"


def open_other_period():
    ss = st.session_state
    try:
        period = f"{int(ss.other_year)}-{ds.MONTHS_ID.index(ss.other_month) + 1:02d}"
    except (TypeError, ValueError):   # tahun dikosongkan, dsb.
        return
    if ds.period_ok(period):
        ss["div_period"] = period
        ss["div_period_pick"] = period


def division_page(div_id: str, div_name: str):
    """Pilih periode lalu isi rincian divisi yang sedang masuk."""
    ss = st.session_state
    st.title(f"Rincian {div_name}")

    cur = current_period()
    wanted = ss.get("div_period")
    if not ds.period_ok(wanted):          # nilai tidak dikenal: kembali ke bulan berjalan
        wanted = cur
        ss["div_period"] = cur
        ss.pop("div_period_pick", None)

    have = {r["period"] for r in ds.list_rincian()
            if r["division_id"] == div_id and ds.period_ok(r["period"])}
    periods = sorted(have | {cur, wanted}, reverse=True)

    p1, p2, _ = st.columns([1.4, 1, 2], vertical_alignment="bottom")
    period = p1.selectbox("Periode", periods, index=periods.index(wanted), key="div_period_pick",
                          format_func=lambda p: ds.period_label(p) + ("" if p in have else " (belum ada)"))
    ss["div_period"] = period
    with p2.popover("Periode lain", width="stretch"):
        st.selectbox("Bulan", ds.MONTHS_ID, key="other_month", index=int(cur[5:]) - 1)
        st.number_input("Tahun", min_value=2000, max_value=2100, value=int(cur[:4]), step=1, key="other_year")
        st.button("Buka periode ini", on_click=open_other_period)

    r = ds.get_rincian(div_id, period)
    if r is None:
        st.info(f"Belum ada rincian {div_name} untuk {ds.period_label(period)}.")
        if st.button("Mulai isi rincian", type="primary"):
            ds.create_rincian(div_id, period)
            st.rerun()
        return
    st.caption(f"Perubahan langsung tersimpan. Terakhir diperbarui {ds.format_dt(r['updated_at'])}.")
    edit_body(div_id, period, r)


# ================================================================== halaman daftar kode
CODES_PAGE_SIZE = 15


def init_code_state(code: str = "", name: str = ""):
    st.session_state.cd_code = code
    st.session_state.cd_name = name


@st.dialog("Kode", width="medium")
def code_dialog(division_id: str, kind: str, old_code: str | None):
    label = "kode induk" if kind == "induk" else "kode sub kegiatan"
    st.text_input("Kode", key="cd_code", placeholder="contoh: 5.1.03.01.001.0001.")
    st.text_input("Uraian", key="cd_name", placeholder="contoh: Belanja Bahan Bangunan")
    if old_code is not None:
        st.caption("Mengubah kode atau uraian tidak mengubah rincian yang sudah tersimpan; "
                   "perubahan berlaku untuk pilihan dropdown berikutnya.")
    b1, b2 = st.columns(2)
    save = b1.button("Simpan", type="primary", width="stretch")
    if b2.button("Batal", width="stretch"):
        st.rerun()
    if save:
        ss = st.session_state
        if old_code is None:
            err = ds.add_code(division_id, kind, ss.cd_code, ss.cd_name)
        else:
            err = ds.update_code(division_id, kind, old_code, ss.cd_code, ss.cd_name)
        if err:
            st.error(err)
            return
        st.toast(f"{label.capitalize()} tersimpan.")
        st.rerun()


def parse_bulk_codes(text: str):
    """Satu baris = satu kode: "kode, uraian". Hanya koma PERTAMA (atau tab, hasil salin
    dari Excel) yang memisahkan, jadi uraian boleh mengandung koma.
    Mengembalikan (daftar (kode, uraian), daftar pesan galat)."""
    pairs, errors = [], []
    for no, line in enumerate(text.splitlines(), start=1):
        line = line.strip()
        if not line:
            continue
        parts = line.split("\t" if "\t" in line else ",", 1)
        code, name = (x.strip() for x in (parts + [""])[:2])
        if code and name:
            pairs.append((code, name))
        else:
            errors.append(f"Baris {no}: {line}")
    return pairs, errors


@st.dialog("Tambah banyak kode", width="large")
def bulk_code_dialog(division_id: str, kind: str):
    ss = st.session_state
    st.write("Tulis satu kode per baris: **kode, uraian**")
    st.text_area("Daftar kode baru", key="bulk_text", height=300,
                 placeholder="5.1.02.01.001.00052., Belanja Makanan dan Minuman Rapat")
    b1, b2 = st.columns(2)
    save = b1.button("Simpan semua", type="primary", width="stretch")
    if b2.button("Batal", width="stretch"):
        st.rerun()
    if save:
        pairs, errors = parse_bulk_codes(ss.bulk_text)
        if errors:
            st.error("Belum ada yang disimpan. Baris berikut harus berisi kode, koma, lalu uraian:\n\n"
                     + "\n".join(f"- {e}" for e in errors))
            return
        if not pairs:
            st.error("Daftar masih kosong.")
            return
        added, skipped = 0, []
        for code, name in pairs:
            if ds.add_code(division_id, kind, code, name):   # isi sudah lengkap, jadi galat = kode sudah ada
                skipped.append(code)
            else:
                added += 1
        ss[f"bulk-result-{division_id}-{kind}"] = (added, skipped)
        st.rerun()


def code_usage(division_id: str, kind: str, code: str) -> int:
    """Berapa kali kode dipakai divisi ini di bulan berjalan."""
    r = ds.get_rincian(division_id, current_period())
    if r is None:
        return 0
    items = r["groups"] if kind == "induk" else [e for g in r["groups"] for e in g["entries"]]
    return sum(1 for x in items if x["kind"] == "code" and x["code"] == code)


@st.dialog("Hapus kode?")
def delete_code_dialog(division_id: str, kind: str, code: str, name: str):
    st.write(f"**{code}**  \n{name}")
    total = code_usage(division_id, kind, code)
    month = ds.period_label(current_period())
    if total:
        st.warning(f"**Kode ini dipakai {total} kali di bulan {month}.**")
    else:
        st.info(f"Kode ini belum dipakai di bulan {month}.")
    st.write("Rincian yang sudah memakai kode ini tetap tersimpan, dengan tanda (dihapus).")
    b1, b2 = st.columns(2)
    if b1.button("Ya, hapus", type="primary", width="stretch"):
        ds.delete_code(division_id, kind, code)
        st.toast("Kode dihapus.")
        st.rerun()
    if b2.button("Batal", width="stretch"):
        st.rerun()


def code_list(division_id: str, kind: str, title: str):
    ss = st.session_state
    items = ds.list_codes(division_id, kind)
    uid = f"{division_id}-{kind}"   # agar widget tiap divisi terpisah
    st.subheader(title)

    s1, s2, s3 = st.columns([3, 1.2, 1.6])
    q = s1.text_input("Cari", key=f"q-{uid}", placeholder="Cari kode atau uraian…",
                      label_visibility="collapsed")
    if s2.button("+ Tambah", key=f"add-code-{uid}", type="primary", width="stretch"):
        init_code_state()
        code_dialog(division_id, kind, None)
    if s3.button("+ Tambah banyak", key=f"bulk-code-{uid}", width="stretch"):
        ss["bulk_text"] = ""
        bulk_code_dialog(division_id, kind)

    result = ss.pop(f"bulk-result-{uid}", None)
    if result:
        added, skipped = result
        if added:
            st.success(f"{added} kode baru ditambahkan.")
        if skipped:
            st.warning(f"{len(skipped)} kode dilewati karena sudah ada di daftar: " + ", ".join(skipped))

    ql = q.strip().lower()
    rows = sorted(items, key=lambda c: c["code"])
    if ql:
        rows = [c for c in rows if ql in c["code"].lower() or ql in c["name"].lower()]

    # tampilkan sebagian dulu; kembali ke awal bila kata pencarian berubah
    if ss.get(f"qprev-{uid}") != q:
        ss[f"limit-{uid}"] = CODES_PAGE_SIZE
        ss[f"qprev-{uid}"] = q
    limit = ss.get(f"limit-{uid}", CODES_PAGE_SIZE)
    visible = rows[:limit]

    st.markdown(f"<style>.st-key-head-{uid} {{ border-bottom: 2px solid rgba(128,128,128,.55); "
                f"padding: .15rem .6rem; }}</style>", unsafe_allow_html=True)
    stripe_rows(f"row-{uid}", len(visible))

    widths = [2.4, 2.8, 1, 1.2]
    with st.container(key=f"head-{uid}"):
        h = st.columns(widths)
        h[0].markdown("**Kode**")
        h[1].markdown("**Uraian**")

    if not visible:
        st.info("Tidak ada kode yang cocok." if ql else "Daftar masih kosong.")
    for i, c in enumerate(visible):
        with st.container(key=f"row-{uid}-{i}"):
            r = st.columns(widths, vertical_alignment="center")
            r[0].write(c["code"])
            r[1].write(c["name"])
            if r[2].button("Ubah", key=f"cedit-{uid}-{c['code']}", width="stretch"):
                init_code_state(c["code"], c["name"])
                code_dialog(division_id, kind, c["code"])
            if r[3].button("Hapus", key=f"cdel-{uid}-{c['code']}", width="stretch"):
                delete_code_dialog(division_id, kind, c["code"], c["name"])

    st.caption(f"Menampilkan {len(visible)} dari {len(rows)}"
               + (f" yang cocok (total {len(items)})" if ql else ""))
    if len(rows) > limit:
        if st.button(f"Tampilkan {CODES_PAGE_SIZE} lagi", key=f"more-{uid}"):
            ss[f"limit-{uid}"] = limit + CODES_PAGE_SIZE
            st.rerun()


def codes_of(division_id: str):
    """Daftar kode induk dan sub kegiatan milik satu divisi."""
    left, right = st.tabs(["Kode Induk", "Kode Sub Kegiatan"])
    with left:
        code_list(division_id, "induk", "Kode Induk")
    with right:
        code_list(division_id, "sub", "Kode Sub Kegiatan")


def codes_page(division_id: str, div_name: str):
    st.title(f"Daftar Kode: {div_name}")
    st.caption("Kode induk dan kode sub kegiatan yang muncul di dropdown. "
               "Kode baru langsung bisa dipilih di rincian.")
    codes_of(division_id)


# ================================================================== halaman dashboard
def show_details(r: dict):
    """Isi rincian: per kode induk, dengan tabel entrinya."""
    no = 0
    for gi, g in enumerate(r["groups"]):
        if gi > 0:
            group_divider()
        code = code_text(g, ds.list_codes(r["division_id"], "induk"))
        st.subheader(f"{code}  {' '.join(g['uraian'].split())}", anchor=False)
        st.write(f"Subtotal: {ds.rupiah(ds.group_subtotal(g))}")
        rows = []
        for e in g["entries"]:
            no += 1
            rows.append({
                "No.": no,
                "Tanggal": ds.format_date(e.get("tanggal")),
                "Kode Sub Kegiatan": code_text(e, ds.list_codes(r["division_id"], "sub")),
                "Uraian Pengeluaran": e["uraian"],
                "Pajak": f"{TAXES[e['tax']]}: {ds.rupiah(e['tax_amt'])}" if e["tax"] is not None else "–",
                "Jumlah": ds.rupiah(e["jumlah"]),
            })
        if rows:
            st.table(rows, hide_index=True)
        else:
            st.caption("Belum ada entri.")


def dashboard(divisions, div_name):
    ss = st.session_state
    all_rincian = ds.list_rincian()
    periods = sorted({r["period"] for r in all_rincian}, reverse=True)

    st.title("Dashboard Rincian Pengeluaran")
    st.caption("Pantau isian tiap divisi, ubah isinya, dan unduh file Excel-nya. Periode lama tetap tersimpan.")

    # ---- filter
    f1, f2, _ = st.columns([1.2, 1.2, 2])
    period_opts = ["Semua periode"] + periods
    period = f1.selectbox("Periode", period_opts, index=1 if periods else 0,
                          format_func=lambda p: p if p == "Semua periode" else ds.period_label(p))
    div_opts = ["Semua divisi"] + [d["id"] for d in divisions]
    div_sel = f2.selectbox("Divisi", div_opts,
                           format_func=lambda i: i if i == "Semua divisi" else div_name[i])

    # ---- baris yang ditampilkan
    shown = [r for r in all_rincian
             if (period == "Semua periode" or r["period"] == period)
             and (div_sel == "Semua divisi" or r["division_id"] == div_sel)]
    missing = []
    if period != "Semua periode":
        have = {r["division_id"] for r in all_rincian if r["period"] == period}
        missing = [d for d in divisions if d["id"] not in have
                   and (div_sel == "Semua divisi" or d["id"] == div_sel)]

    # ---- ringkasan
    m1, m2, m3, m4 = st.columns(4)
    if period != "Semua periode":
        m1.metric("Divisi sudah mengisi", f"{len(shown)} dari {len(shown) + len(missing)}")
        m2.metric("Belum ada rincian", len(missing))
    else:
        m1.metric("Jumlah file rincian", len(shown))
        m2.metric("Periode tersimpan", len(periods))
    m3.metric("Total entri", sum(ds.count_entries(r) for r in shown))
    m4.metric("Total Jumlah", ds.rupiah(sum(ds.total_jumlah(r) for r in shown)))

    # ---- unduh semua
    st.divider()
    h1, h2 = st.columns([3, 1.4])
    h1.subheader("Rincian per divisi")
    if shown:
        all_periods = period == "Semua periode"
        order = {d["id"]: i for i, d in enumerate(divisions)}
        # urut per divisi; bila semua periode, bulan terbaru lebih dulu (shown sudah begitu)
        sheets = [(div_name.get(r["division_id"], r["division_id"]),
                   f"{ds.MONTHS_SHORT[int(r['period'][5:]) - 1]} {r['period'][:4]}"
                   if all_periods and ds.period_ok(r["period"]) else "", r)
                  for r in sorted(shown, key=lambda r: order.get(r["division_id"], len(order)))]
        xname = "rincian-semua-periode.xlsx" if all_periods else f"rincian-{period}.xlsx"
        h2.download_button("Unduh semua (Excel)", data=combined_bytes(sheets), file_name=xname,
                           mime=XLSX_MIME, width="stretch")

    # ---- tabel
    widths = [1.8, 1.4, 0.7, 1.7, 1.6, 1.1, 1.3]
    head = st.columns(widths)
    for c, t in zip(head, ["Divisi", "Periode", "Entri", "Total Jumlah", "Terakhir diperbarui", "", ""]):
        if t:
            c.markdown(f"**{t}**")

    if not shown and not missing:
        st.info("Tidak ada rincian yang cocok dengan filter ini.")

    stripe_rows("dash", len(shown) + len(missing))
    for i, r in enumerate(shown):
        box = st.container(key=f"dash-{i}")
        cols = box.columns(widths)
        cols[0].write(div_name.get(r["division_id"], r["division_id"]))
        cols[1].write(ds.period_label(r["period"]))
        cols[2].write(str(ds.count_entries(r)))
        cols[3].write(ds.rupiah(ds.total_jumlah(r)))
        cols[4].write(ds.format_dt(r["updated_at"]))
        if cols[5].button("Ubah", key=f"edit-{r['division_id']}-{r['period']}", width="stretch"):
            ss["edit_target"] = (r["division_id"], r["period"])
            st.rerun()
        cols[6].download_button("Unduh Excel", data=excel_bytes(r), file_name=file_name(r),
                                mime=XLSX_MIME, key=f"dl-{r['division_id']}-{r['period']}",
                                width="stretch")
        with box.expander("Lihat isi rincian"):
            show_details(r)

    for i, d in enumerate(missing, start=len(shown)):
        cols = st.container(key=f"dash-{i}").columns(widths)
        cols[0].write(d["name"])
        cols[1].write(ds.period_label(period))
        cols[2].write("0")
        cols[3].write("–")
        cols[4].caption("Belum ada rincian untuk periode ini")
        if cols[5].button("Buat", key=f"new-{d['id']}", width="stretch",
                          help="Buat rincian kosong untuk divisi ini, lalu isi sendiri"):
            ds.create_rincian(d["id"], period)
            ss["edit_target"] = (d["id"], period)
            st.rerun()
        cols[6].button("Unduh Excel", disabled=True, key=f"dl-x-{d['id']}", width="stretch")


PW_PAGE = "Ganti Kata Sandi"
PAGES = {"admin": ["Rincian Divisi", "Daftar Kode", PW_PAGE], "divisi": ["Rincian", "Daftar Kode", PW_PAGE]}


def pick_codes(division_id: str):
    st.session_state["code_div"] = division_id


def go_to(page: str):
    st.session_state["page"] = page
    st.session_state.pop("edit_target", None)


def main():
    apply_style(st.session_state.get("role"))
    try:
        ds.init()
    except Exception as e:
        st.title("Database tidak bisa dihubungi")
        st.error("Periksa TURSO_DATABASE_URL dan TURSO_AUTH_TOKEN di secrets.toml, dan pastikan "
                 "server punya akses internet. Bila masih gagal, hubungi pengelola aplikasi.")
        st.caption(f"Rincian teknis: {type(e).__name__}: {e}")
        st.stop()
    if not require_login():
        return
    ss = st.session_state
    if ss.get("set_cookie"):
        cookie_script(ss.pop("set_cookie"))
    divisions = ds.list_divisions()
    div_name = {d["id"]: d["name"] for d in divisions}

    role = ss["role"]
    mine = ss.get("div_id")
    if role == "divisi" and mine not in div_name:
        logout()
        st.rerun()

    st.sidebar.write(f"Masuk sebagai: **{div_name[mine] if role == 'divisi' else 'Admin'}**")
    _, dev = password_setup()
    pages = [p for p in PAGES[role] if not (dev and p == PW_PAGE)]   # mode pengembangan: tak ada kata sandi
    page = ss.get("page", pages[0])
    for name in pages:
        nested = role == "admin" and name == "Daftar Kode"   # punya sub-menu per divisi
        icon = None
        if nested:
            icon = ":material/expand_more:" if page == name else ":material/chevron_right:"
        st.sidebar.button(name, key=f"nav-{name}", on_click=go_to, args=(name,), width="stretch",
                          type="primary" if name == page else "secondary", icon=icon)
        if nested and page == name:
            chosen = ss.get("code_div") if ss.get("code_div") in div_name else divisions[0]["id"]
            for d in divisions:
                st.sidebar.container(key=f"navsub-{d['id']}").button(
                    d["name"], key=f"codes-of-{d['id']}", on_click=pick_codes, args=(d["id"],),
                    width="stretch", type="primary" if d["id"] == chosen else "tertiary")
    st.sidebar.divider()
    st.sidebar.button("Keluar", on_click=logout, width="stretch")

    if page == PW_PAGE:
        password_page(ADMIN_USER if role == "admin" else mine)
        return
    if page == "Daftar Kode":
        division_id = mine if role == "divisi" else chosen
        codes_page(division_id, div_name[division_id])
        return
    if role == "divisi":
        division_page(mine, div_name[mine])
        return

    target = ss.get("edit_target")
    if target:
        edit_view(target[0], target[1], div_name.get(target[0], target[0]))
    else:
        dashboard(divisions, div_name)


main()