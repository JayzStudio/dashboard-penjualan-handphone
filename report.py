"""
Pembuat laporan Excel untuk Dashboard Penjualan HP (Jayz Studio).

Isi workbook:
  Ringkasan       : KPI, temuan utama, filter yang dipakai, info pembersihan data
  Brand           : unit, persentase, rata-rata harga, omzet per brand + grafik
  Model           : semua model + brand-nya + grafik 10 teratas
  Warna           : unit per warna + grafik + tabel warna per brand
  Storage & Harga : unit & harga per storage + 2 grafik + korelasi
  Kualitas Data   : jumlah baris, nilai kosong per kolom, duplikat, outlier
  Data Bersih     : data klien yang sudah dibersihkan, diurutkan per brand
"""
from datetime import datetime
from zoneinfo import ZoneInfo
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BLUE = "1F4E79"
LIGHT = "DDEBF7"
TITLE_FONT = Font(bold=True, size=16, color=BLUE)
SUB_FONT = Font(bold=True, size=12, color=BLUE)
HEAD_FONT = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=BLUE)
BAND_FILL = PatternFill("solid", fgColor=LIGHT)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY = "#,##0.00"
INT = "#,##0"
PCT = "0.0%"


def _title(ws, text, subtitle=None):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(italic=True, color="595959")


def _table(ws, df, start_row, start_col=1, formats=None, banded=True):
    """Tulis DataFrame sebagai tabel berformat. Return (baris_header, baris_terakhir)."""
    formats = formats or {}
    for j, col in enumerate(df.columns):
        c = ws.cell(row=start_row, column=start_col + j, value=str(col))
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, val in enumerate(row):
            if pd.isna(val):
                val = None
            elif hasattr(val, "item"):  # numpy -> python
                val = val.item()
            c = ws.cell(row=start_row + i, column=start_col + j, value=val)
            c.border = BORDER
            fmt = formats.get(df.columns[j])
            if fmt:
                c.number_format = fmt
            if banded and i % 2 == 0:
                c.fill = BAND_FILL
    return start_row, start_row + len(df)


def _widths(ws, min_w=10, max_w=45):
    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        longest = max((len(str(c.value)) for c in col_cells
                       if c.value is not None and c.row > 2), default=0)
        ws.column_dimensions[letter].width = max(min_w, min(max_w, longest + 3))


def _bar_chart(ws, title, cat_col, val_col, head_row, last_row, anchor,
               horizontal=False, y_title=None, color="2563EB", width=18, height=9):
    chart = BarChart()
    chart.type = "bar" if horizontal else "col"
    chart.title = title
    chart.legend = None
    chart.width, chart.height = width, height
    if y_title:
        chart.y_axis.title = y_title
    data = Reference(ws, min_col=val_col, min_row=head_row, max_row=last_row)
    cats = Reference(ws, min_col=cat_col, min_row=head_row + 1, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = color
    chart.series[0].graphicalProperties.line.solidFill = color
    if horizontal:
        chart.x_axis.scaling.orientation = "maxMin"  # urutan terbesar di atas
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    ws.add_chart(chart, anchor)


def build_report(*, source, filters, kpis, insights, cleaning, missing_per_col,
                 brand, model, color, color_by_brand, storage, corr, clean_data):
    wb = Workbook()
    bulan = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
             "Agustus", "September", "Oktober", "November", "Desember"]
    now = datetime.now(ZoneInfo("Asia/Jakarta"))
    stamp = f"{now.day} {bulan[now.month - 1]} {now.year}, {now:%H:%M} WIB"

    # ---------- Ringkasan ----------
    ws = wb.active
    ws.title = "Ringkasan"
    _title(ws, "Laporan Analisis Penjualan HP", f"Sumber data: {source} · Dibuat {stamp}")
    ws["A4"] = "Angka utama"
    ws["A4"].font = SUB_FONT
    _, end = _table(ws, pd.DataFrame(kpis, columns=["Metrik", "Nilai"]), 5,
                    formats={"Nilai": "#,##0.##"})
    row = end + 2
    ws.cell(row=row, column=1, value="Temuan utama").font = SUB_FONT
    for i, text in enumerate(insights, start=1):
        ws.cell(row=row + i, column=1, value=f"{i}. {text}")
        ws.merge_cells(start_row=row + i, start_column=1, end_row=row + i, end_column=6)
        ws.cell(row=row + i, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row + i].height = 32
    row += len(insights) + 2
    ws.cell(row=row, column=1, value="Filter yang dipakai").font = SUB_FONT
    _, end = _table(ws, pd.DataFrame(filters, columns=["Filter", "Nilai"]), row + 1)
    row = end + 2
    ws.cell(row=row, column=1, value="Pembersihan data").font = SUB_FONT
    _table(ws, pd.DataFrame(cleaning, columns=["Langkah", "Jumlah baris"]), row + 1,
           formats={"Jumlah baris": INT})
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 40
    for letter in "CDEF":
        ws.column_dimensions[letter].width = 14

    # ---------- Brand ----------
    ws = wb.create_sheet("Brand")
    _title(ws, "Penjualan per Brand", "Diurutkan dari unit terbanyak")
    h, last = _table(ws, brand, 4, formats={"Unit": INT, "Persentase": PCT,
                                             "Rata-rata harga": MONEY, "Omzet": MONEY})
    _widths(ws)
    _bar_chart(ws, "15 brand terlaris (unit)", 1, 2, h, min(last, h + 15), "H4", horizontal=True)

    # ---------- Model ----------
    ws = wb.create_sheet("Model")
    _title(ws, "Penjualan per Model", "Semua model, diurutkan dari unit terbanyak")
    h, last = _table(ws, model, 4, formats={"Unit": INT, "Rata-rata harga": MONEY})
    _widths(ws)
    _bar_chart(ws, "10 model terpopuler", 1, 3, h, min(last, h + 10), "G4",
               horizontal=True, color="0D9488")

    # ---------- Warna ----------
    ws = wb.create_sheet("Warna")
    _title(ws, "Permintaan per Warna")
    h, last = _table(ws, color, 4, formats={"Unit": INT, "Persentase": PCT})
    _bar_chart(ws, "Unit terjual per warna", 1, 2, h, last, "F4", color="7C3AED")
    row = max(last, 22) + 3
    ws.cell(row=row, column=1, value="Unit per brand & warna (warna terlaris di kiri)").font = SUB_FONT
    pivot = color_by_brand.reset_index()
    _table(ws, pivot, row + 1, formats={c: INT for c in pivot.columns[1:]})
    _widths(ws)

    # ---------- Storage & Harga ----------
    ws = wb.create_sheet("Storage & Harga")
    _title(ws, "Pengaruh Storage terhadap Harga & Penjualan")
    h, last = _table(ws, storage, 4, formats={
        "Unit": INT, "Rata-rata harga": MONEY, "Median harga": MONEY,
        "Termurah": MONEY, "Termahal": MONEY})
    _bar_chart(ws, "Unit terjual per storage", 1, 2, h, last, "A" + str(last + 3),
               width=14, height=8)
    _bar_chart(ws, "Rata-rata harga per storage", 1, 3, h, last, "F" + str(last + 3),
               color="EA580C", width=14, height=8)
    if corr is not None:
        row = last + 21
        ws.cell(row=row, column=1, value="Korelasi (1 = searah kuat, 0 = tidak berhubungan)").font = SUB_FONT
        corr_df = corr.round(2).reset_index().rename(columns={"index": ""})
        _table(ws, corr_df, row + 1, banded=False)
    _widths(ws)

    # ---------- Kualitas Data ----------
    ws = wb.create_sheet("Kualitas Data")
    _title(ws, "Kualitas Data", "Kondisi data sebelum dan sesudah dibersihkan")
    _, end = _table(ws, pd.DataFrame(cleaning, columns=["Langkah", "Jumlah baris"]), 4,
                    formats={"Jumlah baris": INT})
    ws.cell(row=end + 2, column=1, value="Nilai kosong per kolom (data asli)").font = SUB_FONT
    _table(ws, missing_per_col, end + 3, formats={"Jumlah kosong": INT})
    _widths(ws)

    # ---------- Data Bersih ----------
    ws = wb.create_sheet("Data Bersih")
    h, last = _table(ws, clean_data, 1, banded=False)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(clean_data.columns))}{last}"
    for j, col in enumerate(clean_data.columns, start=1):
        if pd.api.types.is_float_dtype(clean_data[col]):
            for r in range(2, last + 1):
                ws.cell(row=r, column=j).number_format = "#,##0.##"
    _widths(ws, max_w=60)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
