"""Membuat file Excel rincian pengeluaran sesuai template.

Aturan format (sama dengan versi halaman HTML):
- Baris induk selalu dicetak lebih dulu, diikuti entri sub kegiatan.
- Pemisah (baris arsir) hanya muncul di antara kode induk.
- Kode "Lainnya": sel kode dikosongkan dan diberi warna merah.
- Baris induk: JUMLAH = SUM entri di bawahnya (rumus asli).
- Baris total: SUM tiap kolom pajak, dan JUMLAH = jumlah baris induk (rumus asli).
"""
import re
from datetime import date
from io import BytesIO

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

# Nama pajak. Nomor urut (indeks) di daftar ini TERSIMPAN di database, jadi jangan diubah urutannya;
# pajak baru ditambahkan di paling akhir.
TAXES = ["PPN", "PPh21", "PPh 22", "PPh 23", "Zakat", "Infaq", "PPh 4(2)"]
# Urutan tampil di formulir dan kolom Excel (kolom D dan seterusnya): PPh 4(2) di antara PPh 23 dan Zakat.
TAX_ORDER = [0, 1, 2, 3, 6, 4, 5]

N_TAX = len(TAXES)
COL_JUMLAH = 4 + N_TAX          # kolom setelah kolom pajak
COL_TANGGAL = COL_JUMLAH + 1

FONT = Font(name="Bookman Old Style", size=10, bold=True)
THIN = Side(style="thin", color="000000")
DOT = Side(style="dotted", color="000000")
RED = PatternFill(fill_type="solid", fgColor="FF0000")
HATCH = PatternFill(fill_type="lightUp", fgColor="808080", bgColor="FFFFFF")
ACC_TAX = '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)'
ACC_RP = '_("Rp"* #,##0_);_("Rp"* (#,##0);_("Rp"* "-"_);_(@_)'
WIDTHS = [6, 24, 62] + [15] * N_TAX + [22, 16]   # lebar kolom: ..., JUMLAH, TANGGAL


def _entry_taxes(e: dict) -> dict:
    """{indeks pajak: nominal}; juga membaca bentuk lama (satu pajak: tax dan tax_amt)."""
    if e.get("taxes") is not None:
        return {int(k): int(v) for k, v in sorted(e["taxes"].items(), key=lambda kv: int(kv[0])) if v}
    if e.get("tax") is not None and e.get("tax_amt"):
        return {int(e["tax"]): int(e["tax_amt"])}
    return {}


def _style_row(ws, r, top, bottom):
    for c in range(1, COL_TANGGAL + 1):
        cell = ws.cell(row=r, column=c)
        cell.font = FONT
        cell.border = Border(left=THIN, right=THIN, top=top, bottom=bottom)
        if 4 <= c < COL_JUMLAH:
            cell.number_format = ACC_TAX
        if c == COL_JUMLAH:
            cell.number_format = ACC_RP
        if c == COL_TANGGAL:
            cell.number_format = "dd/mm/yyyy"


def _fill_sheet(ws, rincian: dict) -> None:
    """Isi satu tab. rincian = {"groups": [{"kind", "code", "uraian", "entries": [...]}, ...]}"""
    for i, w in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Header
    headers = ["No.", "Kode Rek\nSub Keg", "URAIAN PENGELUARAN", *[TAXES[i] for i in TAX_ORDER], "JUMLAH", "TANGGAL"]
    for c, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=text)
        cell.font = FONT
        cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = "A2"

    r = 1
    parent_rows = []
    no = 0

    for gi, g in enumerate(rincian["groups"]):
        # Pemisah hanya di antara kode induk
        if gi > 0:
            r += 1
            _style_row(ws, r, DOT, DOT)
            for c in range(1, COL_TANGGAL + 1):
                ws.cell(row=r, column=c).fill = HATCH
            ws.row_dimensions[r].height = 7

        # Baris induk
        r += 1
        p = r
        parent_rows.append(p)
        _style_row(ws, p, THIN, DOT)
        ws.row_dimensions[p].height = 30
        ws.cell(row=p, column=2, value="" if g["kind"] == "other" else g["code"])
        ws.cell(row=p, column=3, value=g["uraian"])
        ws.cell(row=p, column=2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=p, column=3).alignment = Alignment(vertical="center", wrap_text=True)
        for c in [1] + list(range(4, COL_JUMLAH + 1)):
            ws.cell(row=p, column=c).alignment = Alignment(vertical="center")
        if g["kind"] == "other":
            ws.cell(row=p, column=2).fill = RED

        first = p + 1
        for e in g["entries"]:
            r += 1
            no += 1
            _style_row(ws, r, DOT, DOT)
            ws.row_dimensions[r].height = 30
            ws.cell(row=r, column=1, value=no).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=r, column=2, value="" if e["kind"] == "other" else e["code"]).alignment = Alignment(
                horizontal="center", vertical="center")
            ws.cell(row=r, column=3, value=e["uraian"]).alignment = Alignment(vertical="center", wrap_text=True)
            for idx, amt in _entry_taxes(e).items():   # tiap pajak di kolomnya sendiri
                ws.cell(row=r, column=4 + TAX_ORDER.index(idx), value=amt)
            ws.cell(row=r, column=COL_JUMLAH, value=e["jumlah"])
            if e.get("tanggal"):   # tanggal asli (bukan teks), supaya bisa diurutkan dan disaring di Excel
                ws.cell(row=r, column=COL_TANGGAL, value=date.fromisoformat(e["tanggal"]))
            for c in range(4, COL_JUMLAH + 1):
                ws.cell(row=r, column=c).alignment = Alignment(vertical="center")
            ws.cell(row=r, column=COL_TANGGAL).alignment = Alignment(horizontal="center", vertical="center")
            if e["kind"] == "other":
                ws.cell(row=r, column=2).fill = RED

        last = r
        JL = get_column_letter(COL_JUMLAH)
        ws.cell(row=p, column=COL_JUMLAH, value=f"=SUM({JL}{first}:{JL}{last})" if last >= first else 0)

    last_data = r

    # Baris total
    r += 1
    _style_row(ws, r, THIN, THIN)
    ws.row_dimensions[r].height = 26
    ws.cell(row=r, column=1, value="JUMLAH").alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    for c in range(4, COL_JUMLAH):
        col = get_column_letter(c)
        cell = ws.cell(row=r, column=c, value=f"=SUM({col}2:{col}{last_data})" if parent_rows else 0)
        cell.alignment = Alignment(vertical="center")
    ws.cell(row=r, column=COL_JUMLAH, value="=" + "+".join(f"{get_column_letter(COL_JUMLAH)}{x}" for x in parent_rows) if parent_rows else 0).alignment = Alignment(
        vertical="center")

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def _save(wb) -> bytes:
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_workbook_bytes(rincian: dict) -> bytes:
    """File Excel berisi satu rincian."""
    wb = Workbook()
    wb.active.title = "Rincian"
    _fill_sheet(wb.active, rincian)
    return _save(wb)


def _tab_name(name: str, suffix: str, used: set) -> str:
    """Nama tab yang sah di Excel: maks. 31 karakter, tanpa []:*?/\\, dan tidak kembar."""
    clean = lambda t: re.sub(r"[\[\]:*?/\\]", "-", t).strip(" '")
    name, suffix = clean(name) or "Rincian", clean(suffix)
    n = 1
    while True:
        tail = (f" {suffix}" if suffix else "") + (f" ({n})" if n > 1 else "")
        title = name[:31 - len(tail)].rstrip() + tail
        if title.lower() not in used:
            used.add(title.lower())
            return title
        n += 1


def build_combined_bytes(sheets: list) -> bytes:
    """Satu file Excel, satu tab per rincian. sheets = [(nama, akhiran, rincian), ...]"""
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for name, suffix, rincian in sheets:
        _fill_sheet(wb.create_sheet(_tab_name(name, suffix, used)), rincian)
    return _save(wb)