"""Build the Specialty Coffee Excel BI Analytics Workbook (output/Analisis_Data_Warehouse_BI.xlsx).

Creates a formula-driven Business Intelligence workbook modeled after Kimball Star Schema
with 6 dynamic KPI cards, 6 native Excel charts, 6 live OLAP aggregation tables,
data cleaning audit evidence, data dictionary, DAX measures, and Star Schema sheets.
"""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_PATH = BASE_DIR / "data" / "raw" / "dataset_raw.csv"
PROCESSED_DIR = BASE_DIR / "data" / "processed"
WAREHOUSE_DIR = BASE_DIR / "data" / "warehouse"
SQLITE_PATH = WAREHOUSE_DIR / "dw_specialty_coffee.sqlite"
OUT_XLSX = BASE_DIR / "output" / "Analisis_Data_Warehouse_BI.xlsx"

# Espresso & Roastery Palette (Deep Roast Navy + Warm Caramel/Teal)
NAVY = "1B365D"
TEAL = "0F766E"
BLUE_ACCENT = "2B5B84"
AMBER = "B45309"
LIGHT_BLUE = "EBF2F7"
SOFT_GRAY = "F5F7FA"
BORDER_GRAY = "D0D7DE"
WHITE = "FFFFFF"
TEXT_DARK = "1F2937"
MUTED_TEXT = "4B5563"

FONT_NAME = "Calibri"
THIN_SIDE = Side(style="thin", color=BORDER_GRAY)
MED_NAVY_SIDE = Side(style="medium", color=NAVY)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def style_header_row(ws, row_idx: int, max_col: int, fill_hex: str = NAVY) -> None:
    """Apply consistent header styling across a row."""
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row_idx].height = 24
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = CELL_BORDER


def write_dataframe_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    df: pd.DataFrame,
    table_name: str,
    currency_cols: set[str] | None = None,
    decimal_cols: set[str] | None = None,
    int_cols: set[str] | None = None,
    max_col_width: int = 42,
) -> openpyxl.worksheet.worksheet.Worksheet:
    """Write a DataFrame to a worksheet formatted as a clean Excel Table."""
    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = True

    currency_cols = currency_cols or set()
    decimal_cols = decimal_cols or set()
    int_cols = int_cols or set()

    headers = list(df.columns)
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=h)
    style_header_row(ws, 1, len(headers), fill_hex=NAVY)

    data_font = Font(name=FONT_NAME, size=10, color=TEXT_DARK)
    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for c_idx, val in enumerate(row, start=1):
            col_name = headers[c_idx - 1]
            clean_val = None if pd.isna(val) else val
            cell = ws.cell(row=r_idx, column=c_idx, value=clean_val)
            cell.font = data_font
            cell.border = CELL_BORDER
            if col_name in currency_cols:
                cell.number_format = "$#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in decimal_cols:
                cell.number_format = "#,##0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    end_row = max(2, len(df) + 1)
    end_col_letter = get_column_letter(len(headers))
    tab = Table(displayName=table_name, ref=f"A1:{end_col_letter}{end_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)
    ws.freeze_panes = "A2"

    sample_df = df.head(200)
    for c_idx, col_name in enumerate(headers, start=1):
        max_len = len(str(col_name))
        if len(sample_df) > 0:
            col_max = sample_df[col_name].astype(str).map(len).max()
            max_len = max(max_len, int(col_max))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 12), max_col_width)

    return ws


def add_banner(ws, title: str, subtitle: str, max_col: int = 10) -> None:
    """Create a dark navy title banner across top two rows."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 20

    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name=FONT_NAME, size=15, bold=True, color=WHITE)
    c1.fill = PatternFill("solid", fgColor=NAVY)
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name=FONT_NAME, size=10, italic=True, color="E2E8F0")
    c2.fill = PatternFill("solid", fgColor=BLUE_ACCENT)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def make_clean_datalabels(show_val: bool = True, show_pct: bool = False) -> DataLabelList:
    """Create clean data labels without redundant series/category text."""
    dl = DataLabelList()
    dl.showVal = show_val
    dl.showPercent = show_pct
    dl.showSerName = False
    dl.showCatName = False
    dl.showLegendKey = False
    return dl


def main() -> None:
    """Generate Analisis_Data_Warehouse_BI.xlsx for Specialty Coffee."""
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

    df_clean = pd.read_csv(PROCESSED_DIR / "dataset_cleaned.csv")
    df_rejected = pd.read_csv(PROCESSED_DIR / "rejected_rows.csv")
    cleaning_report = json.loads((PROCESSED_DIR / "cleaning_report.json").read_text(encoding="utf-8"))

    dim_date = pd.read_csv(WAREHOUSE_DIR / "dim_date.csv")
    dim_roaster = pd.read_csv(WAREHOUSE_DIR / "dim_roaster.csv")
    dim_origin = pd.read_csv(WAREHOUSE_DIR / "dim_origin.csv")
    dim_prof = pd.read_csv(WAREHOUSE_DIR / "dim_coffee_profile.csv")
    fact = pd.read_csv(WAREHOUSE_DIR / "fact_coffee_review.csv")

    df_raw_full = pd.read_csv(RAW_PATH, dtype=str, keep_default_na=False)
    df_raw_sample = df_raw_full.head(100).copy()
    if "blind_assessment_raw" in df_raw_sample.columns:
        df_raw_sample["blind_assessment_raw"] = df_raw_sample["blind_assessment_raw"].str.slice(0, 140) + "..."

    n_clean = len(df_clean)
    n_roast = len(dim_roaster)
    n_fact = len(fact)

    wb = openpyxl.Workbook()
    default_ws = wb.active

    # =========================================================================
    # Sheet 1: 00_Ringkasan_&_Rumusan
    # =========================================================================
    ws_sum = wb.create_sheet("00_Ringkasan_&_Rumusan")
    ws_sum.views.sheetView[0].showGridLines = True
    add_banner(
        ws_sum,
        "PROJECT UAS DATA WAREHOUSE — PASAR, KUALITAS & HARGA SPECIALTY COFFEE GLOBAL",
        "Prodi Bisnis Digital (Semester 4) | Dosen Pengampu: Eka Yuniar, S.Kom., MMSI | Batas Pengumpulan: 8 Desember 2026",
        max_col=7,
    )

    meta_rows = [
        ("Judul Proyek", "Perancangan Data Warehouse & Analisis Business Intelligence Pasar Specialty Coffee Global"),
        ("Sumber Data Scraping", "CoffeeReview.com (https://www.coffeereview.com/review/ — HTML Web Scraping 25 halaman via BeautifulSoup4)"),
        ("Arsitektur DW", "Kimball Star Schema — 1 Event Fact Table (fact_coffee_review) + 4 Dimension Tables (dim_date, dim_roaster, dim_origin, dim_coffee_profile)"),
        ("Grain Tabel Fakta", "1 baris = 1 ulasan kopi spesialti unik (review_slug_nk) oleh 1 roaster pada 1 bulan publikasi"),
        ("Standarisasi Harga", "Konversi 7 mata uang (USD, TWD/NT$, CZK/Kč, GBP, SGD, AUD, HKD) & satuan berat (oz/gram) -> USD per 100g"),
        ("Volume Data", f"{cleaning_report['cleaning_summary']['raw_rows']:,} raw -> {n_clean:,} data bersih (syarat minimum >= 250 terpenuhi)"),
    ]
    ws_sum.cell(row=4, column=1, value="INFORMASI PROYEK").font = Font(name=FONT_NAME, size=11, bold=True, color=NAVY)
    for idx, (k, v) in enumerate(meta_rows, start=5):
        ws_sum.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=7)
        ck = ws_sum.cell(row=idx, column=1, value=k)
        ck.font = Font(name=FONT_NAME, size=10, bold=True, color=TEXT_DARK)
        ck.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        ck.border = CELL_BORDER
        ck.alignment = Alignment(horizontal="left", vertical="center")
        cv = ws_sum.cell(row=idx, column=2, value=v)
        cv.font = Font(name=FONT_NAME, size=10, color=TEXT_DARK)
        cv.border = CELL_BORDER
        cv.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_sum.row_dimensions[idx].height = 20

    ws_sum.cell(row=12, column=1, value="RUMUSAN MASALAH, PEMETAAN OLAP & KESIMPULAN ANALISIS").font = Font(
        name=FONT_NAME, size=11, bold=True, color=NAVY
    )
    rm_headers = ["No", "Rumusan Masalah & Tujuan Analisis", "Operasi OLAP", "KPI / Measure Utama", "Temuan & Kesimpulan Kuantitatif", "Rekomendasi Bisnis Digital"]
    for c_i, h in enumerate(rm_headers, start=1):
        ws_sum.cell(row=13, column=c_i, value=h)
    style_header_row(ws_sum, 13, 6, fill_hex=NAVY)

    conn = sqlite3.connect(SQLITE_PATH)
    q_orig = pd.read_sql_query(
        "SELECT o.origin_country, COUNT(*) AS cnt, ROUND(AVG(f.rating_score),2) AS avg_r, ROUND(AVG(f.price_per_100g_usd),2) AS avg_p "
        "FROM fact_coffee_review f JOIN dim_origin o ON f.origin_key=o.origin_key GROUP BY o.origin_country ORDER BY cnt DESC",
        conn,
    )
    q_panama = q_orig[q_orig["origin_country"] == "Panama"].iloc[0]
    q_indo = q_orig[q_orig["origin_country"] == "Indonesia"].iloc[0]
    q_m = pd.read_sql_query(
        "SELECT d.month_name, COUNT(*) AS cnt FROM fact_coffee_review f JOIN dim_date d ON f.date_key=d.date_key GROUP BY d.year_month, d.month_name ORDER BY cnt DESC LIMIT 1",
        conn,
    )
    q_tier = pd.read_sql_query(
        "SELECT p.rating_tier, COUNT(*) AS cnt, ROUND(AVG(f.price_per_100g_usd),2) AS avg_p "
        "FROM fact_coffee_review f JOIN dim_coffee_profile p ON f.coffee_profile_key=p.coffee_profile_key GROUP BY p.rating_tier ORDER BY avg_p DESC",
        conn,
    )
    q_roast = pd.read_sql_query(
        "SELECT r.roaster_name, COUNT(*) AS cnt, ROUND(AVG(f.rating_score),2) AS avg_r, ROUND(AVG(f.price_per_100g_usd),2) AS avg_p "
        "FROM fact_coffee_review f JOIN dim_roaster r ON f.roaster_key=r.roaster_key GROUP BY r.roaster_name ORDER BY cnt DESC LIMIT 2",
        conn,
    )
    q_flav = pd.read_sql_query(
        "SELECT p.flavor_family, COUNT(*) AS cnt, ROUND(AVG(f.rating_score),2) AS avg_r, ROUND(AVG(f.price_per_100g_usd),2) AS avg_p "
        "FROM fact_coffee_review f JOIN dim_coffee_profile p ON f.coffee_profile_key=p.coffee_profile_key GROUP BY p.flavor_family ORDER BY cnt DESC",
        conn,
    )
    conn.close()

    top_o1 = q_orig.iloc[0]
    top_o2 = q_orig[q_orig["origin_country"] == "Ethiopia"].iloc[0]
    exc_row = q_tier[q_tier["rating_tier"] == "Exceptional (95+)"].iloc[0]
    out_row = q_tier[q_tier["rating_tier"] == "Outstanding (93-94)"].iloc[0]
    top_f1 = q_flav.iloc[0]
    top_f2 = q_flav[q_flav["flavor_family"] == "Floral & Tea-Like"].iloc[0]

    rm_rows = [
        (
            1,
            "Negara asal (origin) dan kawasan mana yang mendominasi pasar & meraih skor tertinggi?",
            "Roll-up & Drill-down (origin_region -> origin_country)",
            "Total Reviews, Avg Rating Score",
            f"Colombia terbanyak ({int(top_o1['cnt'])} ulasan / {top_o1['cnt']/n_clean*100:.1f}%, skor {top_o1['avg_r']}), diikuti Ethiopia ({int(top_o2['cnt'])} ulasan, skor {top_o2['avg_r']}). Panama meraih skor rata-rata tertinggi ({q_panama['avg_r']}), sementara Indonesia mencatat skor {q_indo['avg_r']} dengan harga ekonomis (${q_indo['avg_p']}/100g).",
            "Roastery & marketplace kopi Indonesia perlu menonjolkan storytelling single-origin Nusantara karena kualitasnya kompetitif (93.5) di harga terjangkau.",
        ),
        (
            2,
            "Bagaimana tren jumlah rilis kopi, skor kualitas, dan harga antar bulan (Feb–Des 2026)?",
            "Roll-up & Slice (year -> quarter -> month_name)",
            "Total Reviews, Avg Rating, Avg Price/100g",
            f"Tercatat 11 bulan aktif (Feb–Des 2026) dengan puncak ulasan pada {q_m.loc[0,'month_name']} ({int(q_m.loc[0,'cnt'])} ulasan). Rata-rata skor stabil (93.6–94.5), sedangkan rata-rata harga bervariasi ($8.51–$20.44/100g).",
            "Peluncuran seri mikro-lot baru paling ramai menjelang Q3–Q4; kampanye pemasaran digital kopi spesialti efektif difokuskan pada Agustus–November.",
        ),
        (
            3,
            "Apakah skor rating lebih tinggi berbanding lurus dengan harga per 100g (USD)?",
            "Dice (rating_tier x price_tier)",
            "Avg Price/100g (USD), Avg Rating Score",
            f"Ya, korelasi positif kuat: kategori Exceptional (95+, {int(exc_row['cnt'])} kopi) rata-rata berharga ${exc_row['avg_p']:.2f}/100g — hampir 2x lipat dibanding Outstanding (93-94) yang rata-rata ${out_row['avg_p']:.2f}/100g.",
            "Peningkatan skor cupping di atas 95 membuka ruang pricing power premium hingga 2x lipat bagi roastery maupun eksportir biji hijau.",
        ),
        (
            4,
            "Roaster mana yang paling aktif merilis produk & bagaimana positioning harga mereka?",
            "Drill-down & Dice (roaster_activity_tier -> roaster_name x price_tier)",
            "Total Reviews, Active Roasters, Avg Price/100g",
            f"Dari {n_roast} roaster aktif, 10 roaster masuk tier High-Volume (10+). {q_roast.loc[0,'roaster_name']} memimpin volume ({int(q_roast.loc[0,'cnt'])} ulasan, skor {q_roast.loc[0,'avg_r']}, ${q_roast.loc[0,'avg_p']:.2f}/100g), sedangkan {q_roast.loc[1,'roaster_name']} ({int(q_roast.loc[1,'cnt'])} ulasan) fokus segmen ultra-premium (${q_roast.loc[1,'avg_p']:.2f}/100g).",
            "Bisnis kopi dapat memilih dua model: High-Quality Value Leader (skor ~94.7 di kisaran $10/100g) atau Ultra-Reserve Luxury ($60+/100g).",
        ),
        (
            5,
            "Profil rasa (flavor family) dan metode seduh apa yang paling mendominasi segmen premium?",
            "Slice & Pivot (flavor_family x brew_category)",
            "Total Reviews, Avg Rating, Avg Price/100g",
            f"Profil {top_f1['flavor_family']} mendominasi {int(top_f1['cnt'])} ulasan ({top_f1['cnt']/n_clean*100:.1f}%, skor {top_f1['avg_r']}), sementara {top_f2['flavor_family']} ({int(top_f2['cnt'])} ulasan) meraih skor tertinggi ({top_f2['avg_r']}) dan harga tinggi (${top_f2['avg_p']:.2f}/100g). Filter/Pour-Over mendominasi 87.2% pasar.",
            "Rekomendasi produk di e-commerce kopi sebaiknya mengelompokkan katalog berdasarkan flavor family (Fruity, Floral, Chocolate) agar memudahkan konsumen baru.",
        ),
    ]

    for offset, row_vals in enumerate(rm_rows):
        r_i = 14 + offset
        ws_sum.row_dimensions[r_i].height = 56
        for c_i, val in enumerate(row_vals, start=1):
            cell = ws_sum.cell(row=r_i, column=c_i, value=val)
            cell.font = Font(name=FONT_NAME, size=9.5, bold=(c_i == 1), color=TEXT_DARK)
            cell.border = CELL_BORDER
            cell.alignment = Alignment(
                horizontal="center" if c_i == 1 else "left",
                vertical="center",
                wrap_text=True,
            )
            if offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=SOFT_GRAY)

    for i, w in enumerate([6, 36, 26, 24, 48, 42, 14], start=1):
        ws_sum.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # Sheet 2: 01_Dashboard_BI
    # =========================================================================
    ws_dash = wb.create_sheet("01_Dashboard_BI")
    ws_dash.views.sheetView[0].showGridLines = True
    add_banner(
        ws_dash,
        "DASHBOARD BUSINESS INTELLIGENCE — PASAR SPECIALTY COFFEE GLOBAL",
        "Seluruh angka KPI dan Tabel OLAP dihitung dinamis dengan formula Excel dari Star Schema (499 Review Kopi, 148 Roaster, 11 Bulan)",
        max_col=14,
    )

    fact_end = n_fact + 1
    roast_end = n_roast + 1
    clean_end = n_clean + 1

    # Columns in 04_Fact_Coffee_Review:
    # A=review_fact_id, G=review_count, H=has_price_flag, J=rating_score, M=price_per_100g_usd
    # Columns in 06_Dataset_Cleaned:
    # D=roaster_name, E=roaster_activity_tier, F=origin_country, G=origin_region,
    # H=is_single_origin_flag, I=brew_category, J=flavor_family, K=rating_score,
    # L=rating_tier, M=year_month, P=has_price_flag, S=price_per_100g_usd, T=price_tier

    kpi_specs = [
        ("TOTAL COFFEE REVIEWS", f"=SUM('04_Fact_Coffee_Review'!$G$2:$G${fact_end})", "#,##0", 2),
        ("ACTIVE ROASTERS", f"=COUNTA('05_Dim_Roaster'!$A$2:$A${roast_end})", "#,##0", 4),
        ("AVG RATING SCORE", f"=AVERAGE('04_Fact_Coffee_Review'!$J$2:$J${fact_end})", "0.00", 6),
        ("AVG PRICE / 100G (USD)", f"=IFERROR(AVERAGEIFS('04_Fact_Coffee_Review'!$M$2:$M${fact_end},'04_Fact_Coffee_Review'!$H$2:$H${fact_end},1),0)", "$#,##0.00", 8),
        ("SINGLE ORIGIN SHARE", f"=IFERROR(COUNTIF('06_Dataset_Cleaned'!$H$2:$H${clean_end},1)/COUNTA('06_Dataset_Cleaned'!$A$2:$A${clean_end}),0)", "0.0%", 10),
        ("EXCEPTIONAL (95+) %", f"=IFERROR(COUNTIF('06_Dataset_Cleaned'!$L$2:$L${clean_end},\"Exceptional (95+)\")/COUNTA('06_Dataset_Cleaned'!$A$2:$A${clean_end}),0)", "0.0%", 12),
    ]
    ws_dash.row_dimensions[4].height = 18
    ws_dash.row_dimensions[5].height = 30
    ws_dash.row_dimensions[6].height = 10

    for label, formula, num_fmt, start_col in kpi_specs:
        end_col = start_col + 1
        ws_dash.merge_cells(start_row=4, start_column=start_col, end_row=4, end_column=end_col)
        ws_dash.merge_cells(start_row=5, start_column=start_col, end_row=5, end_column=end_col)
        c_lbl = ws_dash.cell(row=4, column=start_col, value=label)
        c_lbl.font = Font(name=FONT_NAME, size=8.5, bold=True, color=MUTED_TEXT)
        c_lbl.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        c_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl.border = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_NAVY_SIDE)

        c_val = ws_dash.cell(row=5, column=start_col, value=formula)
        c_val.font = Font(name=FONT_NAME, size=16, bold=True, color=NAVY)
        c_val.fill = PatternFill("solid", fgColor=WHITE)
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = Border(left=THIN_SIDE, right=THIN_SIDE, bottom=THIN_SIDE)

        ws_dash.cell(row=4, column=end_col).border = Border(right=THIN_SIDE, top=MED_NAVY_SIDE)
        ws_dash.cell(row=5, column=end_col).border = Border(right=THIN_SIDE, bottom=THIN_SIDE)

    clean_ref = "'06_Dataset_Cleaned'"

    # --- OLAP 1: Top 10 Origins (Rows 59-71, Cols B..G) ---
    ws_dash.cell(row=59, column=2, value="OLAP 1: TOP 10 ORIGIN KOPI, SKOR & HARGA / 100G (RM 1)").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Negara Asal (Origin)", "Kawasan", "Jumlah Review", "% Share", "Avg Rating", "Avg Price/100g"], start=2):
        cell = ws_dash.cell(row=60, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    top10_orig = (
        df_clean.groupby(["origin_country", "origin_region"])
        .size()
        .reset_index(name="cnt")
        .sort_values("cnt", ascending=False)
        .head(10)
    )
    olap1_start = 61
    for i, rec in enumerate(top10_orig.itertuples(index=False)):
        r = olap1_start + i
        ws_dash.cell(row=r, column=2, value=rec.origin_country)
        ws_dash.cell(row=r, column=3, value=rec.origin_region)
        c1 = ws_dash.cell(row=r, column=4, value=f'=COUNTIF({clean_ref}!$F$2:$F${clean_end}, B{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=5, value=f'=IFERROR(D{r}/$B$5, 0)')
        c2.number_format = "0.0%"
        c3 = ws_dash.cell(row=r, column=6, value=f'=IFERROR(AVERAGEIF({clean_ref}!$F$2:$F${clean_end}, B{r}, {clean_ref}!$K$2:$K${clean_end}), 0)')
        c3.number_format = "0.00"
        c4 = ws_dash.cell(
            row=r,
            column=7,
            value=f'=IF(COUNTIFS({clean_ref}!$F$2:$F${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1)>0, AVERAGEIFS({clean_ref}!$S$2:$S${clean_end}, {clean_ref}!$F$2:$F${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1), 0)',
        )
        c4.number_format = "$#,##0.00"
        for c in range(2, 8):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER
    olap1_end = olap1_start + len(top10_orig) - 1

    # --- OLAP 2: Monthly Trend (Rows 59-71, Cols I..M) ---
    ws_dash.cell(row=59, column=9, value="OLAP 2: TREN BULANAN RILIS, SKOR & HARGA (RM 2)").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Tahun-Bulan", "Bulan", "Jumlah Review", "Avg Rating", "Avg Price/100g"], start=9):
        cell = ws_dash.cell(row=60, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    olap2_start = 61
    for i, d_rec in enumerate(dim_date.itertuples(index=False)):
        r = olap2_start + i
        ws_dash.cell(row=r, column=9, value=d_rec.year_month).alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.cell(row=r, column=10, value=d_rec.month_name)
        c1 = ws_dash.cell(row=r, column=11, value=f'=COUNTIF({clean_ref}!$M$2:$M${clean_end}, I{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=12, value=f'=IFERROR(AVERAGEIF({clean_ref}!$M$2:$M${clean_end}, I{r}, {clean_ref}!$K$2:$K${clean_end}), 0)')
        c2.number_format = "0.00"
        c3 = ws_dash.cell(
            row=r,
            column=13,
            value=f'=IF(COUNTIFS({clean_ref}!$M$2:$M${clean_end}, I{r}, {clean_ref}!$P$2:$P${clean_end}, 1)>0, AVERAGEIFS({clean_ref}!$S$2:$S${clean_end}, {clean_ref}!$M$2:$M${clean_end}, I{r}, {clean_ref}!$P$2:$P${clean_end}, 1), 0)',
        )
        c3.number_format = "$#,##0.00"
        for c in range(9, 14):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER
    olap2_end = olap2_start + len(dim_date) - 1

    # --- OLAP 3: Rating Tier vs Price/100g (Rows 73-78, Cols B..F) ---
    ws_dash.cell(row=73, column=2, value="OLAP 3: KORELASI RATING TIER VS HARGA/100G (RM 3)").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Rating Tier", "Jumlah Review", "% Share", "Avg Rating", "Avg Price/100g"], start=2):
        cell = ws_dash.cell(row=74, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    rt_order = ["Exceptional (95+)", "Outstanding (93-94)", "Very Good (90-92)", "Good (<90)"]
    olap3_start = 75
    for i, rt in enumerate(rt_order):
        r = olap3_start + i
        ws_dash.cell(row=r, column=2, value=rt)
        c1 = ws_dash.cell(row=r, column=3, value=f'=COUNTIF({clean_ref}!$L$2:$L${clean_end}, B{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=4, value=f'=IFERROR(C{r}/$B$5, 0)')
        c2.number_format = "0.0%"
        c3 = ws_dash.cell(row=r, column=5, value=f'=IF(C{r}>0, AVERAGEIF({clean_ref}!$L$2:$L${clean_end}, B{r}, {clean_ref}!$K$2:$K${clean_end}), 0)')
        c3.number_format = "0.00"
        c4 = ws_dash.cell(
            row=r,
            column=6,
            value=f'=IF(COUNTIFS({clean_ref}!$L$2:$L${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1)>0, AVERAGEIFS({clean_ref}!$S$2:$S${clean_end}, {clean_ref}!$L$2:$L${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1), 0)',
        )
        c4.number_format = "$#,##0.00"
        for c in range(2, 7):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER
    olap3_end = olap3_start + len(rt_order) - 1

    # --- OLAP 4: Flavor Family Breakdown (Rows 81-88, Cols B..F) ---
    ws_dash.cell(row=81, column=2, value="OLAP 4: DISTRIBUSI PROFIL RASA & SKOR (RM 5)").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Flavor Family", "Jumlah Review", "% Share", "Avg Rating", "Avg Price/100g"], start=2):
        cell = ws_dash.cell(row=82, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    flav_order = df_clean["flavor_family"].value_counts().index.tolist()
    olap4_start = 83
    for i, flv in enumerate(flav_order):
        r = olap4_start + i
        ws_dash.cell(row=r, column=2, value=flv)
        c1 = ws_dash.cell(row=r, column=3, value=f'=COUNTIF({clean_ref}!$J$2:$J${clean_end}, B{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=4, value=f'=IFERROR(C{r}/$B$5, 0)')
        c2.number_format = "0.0%"
        c3 = ws_dash.cell(row=r, column=5, value=f'=IF(C{r}>0, AVERAGEIF({clean_ref}!$J$2:$J${clean_end}, B{r}, {clean_ref}!$K$2:$K${clean_end}), 0)')
        c3.number_format = "0.00"
        c4 = ws_dash.cell(
            row=r,
            column=6,
            value=f'=IF(COUNTIFS({clean_ref}!$J$2:$J${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1)>0, AVERAGEIFS({clean_ref}!$S$2:$S${clean_end}, {clean_ref}!$J$2:$J${clean_end}, B{r}, {clean_ref}!$P$2:$P${clean_end}, 1), 0)',
        )
        c4.number_format = "$#,##0.00"
        for c in range(2, 7):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER
    olap4_end = olap4_start + len(flav_order) - 1

    # --- OLAP 5: Top 10 Roasters (Rows 74-85, Cols I..M) ---
    ws_dash.cell(row=74, column=9, value="OLAP 5: TOP 10 ROASTER PALING AKTIF (RM 4)").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Nama Roaster", "Tier Aktivitas", "Jumlah Review", "Avg Rating", "Avg Price/100g"], start=9):
        cell = ws_dash.cell(row=75, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name=FONT_NAME, size=9.5, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    top10_roast = (
        df_clean.groupby(["roaster_name", "roaster_activity_tier"])
        .agg(cnt=("review_slug_nk", "count"), avg_r=("rating_score", "mean"))
        .reset_index()
        .sort_values(["cnt", "avg_r"], ascending=[False, False])
        .head(10)
    )
    olap5_start = 76
    for i, rrec in enumerate(top10_roast.itertuples(index=False)):
        r = olap5_start + i
        ws_dash.cell(row=r, column=9, value=rrec.roaster_name)
        ws_dash.cell(row=r, column=10, value=rrec.roaster_activity_tier)
        c1 = ws_dash.cell(row=r, column=11, value=f'=COUNTIF({clean_ref}!$D$2:$D${clean_end}, I{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=12, value=f'=IF(K{r}>0, AVERAGEIF({clean_ref}!$D$2:$D${clean_end}, I{r}, {clean_ref}!$K$2:$K${clean_end}), 0)')
        c2.number_format = "0.00"
        c3 = ws_dash.cell(
            row=r,
            column=13,
            value=f'=IF(COUNTIFS({clean_ref}!$D$2:$D${clean_end}, I{r}, {clean_ref}!$P$2:$P${clean_end}, 1)>0, AVERAGEIFS({clean_ref}!$S$2:$S${clean_end}, {clean_ref}!$D$2:$D${clean_end}, I{r}, {clean_ref}!$P$2:$P${clean_end}, 1), 0)',
        )
        c3.number_format = "$#,##0.00"
        for c in range(9, 14):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER
    olap5_end = olap5_start + len(top10_roast) - 1

    # --- OLAP 6: Price Tier Distribution (Rows 91-97, Cols B..D) ---
    ws_dash.cell(row=91, column=2, value="OLAP 6: DISTRIBUSI SEGMEN HARGA / 100G").font = Font(
        name=FONT_NAME, size=10.5, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Price Tier", "Jumlah Review", "% Share"], start=2):
        cell = ws_dash.cell(row=92, column=idx, value=h)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(name=FONT_NAME, size=9.5, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = CELL_BORDER
    pt_ordered = ["Value (<$5/100g)", "Mid-Premium ($5-$10/100g)", "High-End ($10-$20/100g)", "Ultra-Reserve ($20+/100g)", "Not Specified"]
    for i, pt in enumerate(pt_ordered):
        r = 93 + i
        ws_dash.cell(row=r, column=2, value=pt)
        c1 = ws_dash.cell(row=r, column=3, value=f'=COUNTIF({clean_ref}!$T$2:$T${clean_end}, B{r})')
        c1.number_format = "#,##0"
        c2 = ws_dash.cell(row=r, column=4, value=f'=IFERROR(C{r}/$B$5, 0)')
        c2.number_format = "0.0%"
        for c in range(2, 5):
            ws_dash.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            ws_dash.cell(row=r, column=c).border = CELL_BORDER

    # =========================================================================
    # Embed 6 Native Excel Charts on Rows 8..57 (Clean 2x3 Grid)
    # =========================================================================
    # Chart 1: Top 10 Coffee Origins (Horizontal Bar) -> B8
    ch1 = BarChart()
    ch1.type = "bar"
    ch1.style = 10
    ch1.title = "1. Top 10 Negara Asal (Origin) Kopi Spesialti (RM 1)"
    ch1.legend = None
    data1 = Reference(ws_dash, min_col=4, min_row=60, max_row=olap1_end)
    cats1 = Reference(ws_dash, min_col=2, min_row=olap1_start, max_row=olap1_end)
    ch1.add_data(data1, titles_from_data=True)
    ch1.set_categories(cats1)
    ch1.x_axis.delete = False
    ch1.y_axis.delete = True
    ch1.x_axis.tickLblPos = "low"
    ch1.x_axis.scaling.orientation = "maxMin"
    ch1.dataLabels = make_clean_datalabels(show_val=True)
    ch1.series[0].graphicalProperties.solidFill = NAVY
    ch1.width = 18.0
    ch1.height = 8.4
    ws_dash.add_chart(ch1, "B8")

    # Chart 2: Monthly Review Trend (Line Chart) -> I8
    ch2 = LineChart()
    ch2.style = 10
    ch2.title = "2. Tren Rilis Review Kopi Bulanan 2026 (RM 2)"
    ch2.legend = None
    data2 = Reference(ws_dash, min_col=11, min_row=60, max_row=olap2_end)
    cats2 = Reference(ws_dash, min_col=9, min_row=olap2_start, max_row=olap2_end)
    ch2.add_data(data2, titles_from_data=True)
    ch2.set_categories(cats2)
    ch2.x_axis.delete = False
    ch2.y_axis.delete = False
    ch2.x_axis.tickLblPos = "low"
    ch2.series[0].graphicalProperties.line.solidFill = TEAL
    ch2.series[0].graphicalProperties.line.width = 28000
    ch2.width = 18.0
    ch2.height = 8.4
    ws_dash.add_chart(ch2, "I8")

    # Chart 3: Avg Price/100g by Rating Tier (Column Chart) -> B25
    ch3 = BarChart()
    ch3.type = "col"
    ch3.style = 10
    ch3.title = "3. Rata-rata Harga USD/100g per Rating Tier (RM 3)"
    ch3.legend = None
    data3 = Reference(ws_dash, min_col=6, min_row=74, max_row=olap3_end)
    cats3 = Reference(ws_dash, min_col=2, min_row=olap3_start, max_row=olap3_end)
    ch3.add_data(data3, titles_from_data=True)
    ch3.set_categories(cats3)
    ch3.x_axis.delete = False
    ch3.y_axis.delete = False
    ch3.x_axis.tickLblPos = "low"
    ch3.y_axis.number_format = "$#,##0"
    ch3.dataLabels = make_clean_datalabels(show_val=True)
    ch3.series[0].graphicalProperties.solidFill = BLUE_ACCENT
    ch3.width = 18.0
    ch3.height = 8.4
    ws_dash.add_chart(ch3, "B25")

    # Chart 4: Flavor Family Share (Doughnut Chart) -> I25
    ch4 = DoughnutChart()
    ch4.style = 10
    ch4.title = "4. Pangsa Profil Rasa (Flavor Family) Kopi (RM 5)"
    data4 = Reference(ws_dash, min_col=3, min_row=82, max_row=olap4_end)
    cats4 = Reference(ws_dash, min_col=2, min_row=olap4_start, max_row=olap4_end)
    ch4.add_data(data4, titles_from_data=True)
    ch4.set_categories(cats4)
    ch4.dataLabels = make_clean_datalabels(show_val=False, show_pct=True)
    ch4.width = 18.0
    ch4.height = 8.4
    ws_dash.add_chart(ch4, "I25")

    # Chart 5: Avg Price/100g by Origin (Column Chart) -> B42
    ch5 = BarChart()
    ch5.type = "col"
    ch5.style = 10
    ch5.title = "5. Rata-rata Harga USD/100g Top 10 Origin (RM 1 & 3)"
    ch5.legend = None
    data5 = Reference(ws_dash, min_col=7, min_row=60, max_row=olap1_end)
    ch5.add_data(data5, titles_from_data=True)
    ch5.set_categories(cats1)
    ch5.x_axis.delete = False
    ch5.y_axis.delete = False
    ch5.x_axis.tickLblPos = "low"
    ch5.y_axis.number_format = "$#,##0"
    ch5.series[0].graphicalProperties.solidFill = TEAL
    ch5.width = 18.0
    ch5.height = 8.4
    ws_dash.add_chart(ch5, "B42")

    # Chart 6: Top 10 Roasters (Horizontal Bar) -> I42
    ch6 = BarChart()
    ch6.type = "bar"
    ch6.style = 10
    ch6.title = "6. Top 10 Roaster Paling Aktif (RM 4)"
    ch6.legend = None
    data6 = Reference(ws_dash, min_col=11, min_row=75, max_row=olap5_end)
    cats6 = Reference(ws_dash, min_col=9, min_row=olap5_start, max_row=olap5_end)
    ch6.add_data(data6, titles_from_data=True)
    ch6.set_categories(cats6)
    ch6.x_axis.delete = False
    ch6.y_axis.delete = True
    ch6.x_axis.tickLblPos = "low"
    ch6.x_axis.scaling.orientation = "maxMin"
    ch6.dataLabels = make_clean_datalabels(show_val=True)
    ch6.series[0].graphicalProperties.solidFill = NAVY
    ch6.width = 18.0
    ch6.height = 8.4
    ws_dash.add_chart(ch6, "I42")

    dash_widths = {
        1: 3, 2: 30, 3: 24, 4: 15, 5: 15, 6: 18, 7: 18,
        8: 10, 9: 28, 10: 20, 11: 15, 12: 14, 13: 18, 14: 3,
    }
    for col_i, width_val in dash_widths.items():
        ws_dash.column_dimensions[get_column_letter(col_i)].width = width_val

    # =========================================================================
    # Sheet 3: 02_Data_Cleaning_Audit
    # =========================================================================
    ws_audit = wb.create_sheet("02_Data_Cleaning_Audit")
    ws_audit.views.sheetView[0].showGridLines = True
    add_banner(
        ws_audit,
        "AUDIT DATA CLEANING & ETL PROCESSING — SPECIALTY COFFEE",
        "Dokumentasi kualitas data dari 500 raw records menjadi 499 clean records dengan standarisasi harga USD/100g",
        max_col=6,
    )

    ws_audit.cell(row=4, column=1, value="1. PERBANDINGAN METRIK KUALITAS DATA (BEFORE VS AFTER)").font = Font(
        name=FONT_NAME, size=11, bold=True, color=NAVY
    )
    for idx, h in enumerate(["Aspek Kualitas Data", "Sebelum Cleaning (Raw)", "Sesudah Cleaning (Warehouse)", "Tindakan ETL yang Dilakukan"], start=1):
        ws_audit.cell(row=5, column=idx, value=h)
    style_header_row(ws_audit, 5, 4, fill_hex=NAVY)

    rp = cleaning_report["raw_profile"]
    cs = cleaning_report["cleaning_summary"]
    audit_rows = [
        ("Total Baris Ulasan Kopi", rp["raw_total_rows"], cs["clean_rows"], "Deduplikasi review_slug_nk & (roaster + coffee_name) -> keep latest"),
        ("Baris Duplikat / Ditolak", 0, cs["rejected_rows"], "Dikarantina ke data/processed/rejected_rows.csv beserta alasan"),
        ("Harga Mata Uang Non-USD", rp["raw_non_usd_prices"], 0, "Konversi FX terstandarisasi dari NT$, Kč, £, SGD, AU$, HK$ ke USD"),
        ("Satuan Berat Campuran (oz vs gram)", rp["raw_ounce_units"], cs["price_normalized_count"], "Konversi oz/g ke gram & hitung price_per_100g_usd + perbaikan typo '$70/00'"),
        ("Format Kapsul / Pod (non-gram)", rp["raw_capsule_or_pod_prices"], rp["raw_capsule_or_pod_prices"], "Diklasifikasikan sebagai Capsule/Pod & has_price_flag = 0 agar tidak bias"),
        ("Ekstraksi Negara Asal (Origin)", 0, cs["unique_origins"], "Parsing nama negara & region kopi dari judul serta deskripsi review"),
    ]
    for i, (m, bef, aft, act) in enumerate(audit_rows, start=6):
        ws_audit.cell(row=i, column=1, value=m)
        c_b = ws_audit.cell(row=i, column=2, value=bef)
        c_b.number_format = "#,##0"
        c_b.alignment = Alignment(horizontal="right", vertical="center")
        c_a = ws_audit.cell(row=i, column=3, value=aft)
        c_a.number_format = "#,##0"
        c_a.alignment = Alignment(horizontal="right", vertical="center")
        ws_audit.cell(row=i, column=4, value=act).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_audit.row_dimensions[i].height = 24
        for c in range(1, 5):
            ws_audit.cell(row=i, column=c).font = Font(name=FONT_NAME, size=10, color=TEXT_DARK)
            ws_audit.cell(row=i, column=c).border = CELL_BORDER

    ws_audit.cell(row=14, column=1, value="2. BARIS DITOLAK / DUPLIKAT (QUARANTINE)").font = Font(
        name=FONT_NAME, size=11, bold=True, color=NAVY
    )
    rej_hdrs = list(df_rejected.columns)
    for idx, h in enumerate(rej_hdrs, start=1):
        ws_audit.cell(row=15, column=idx, value=h)
    style_header_row(ws_audit, 15, len(rej_hdrs), fill_hex=TEAL)
    for r_i, row in enumerate(df_rejected.itertuples(index=False, name=None), start=16):
        for c_i, val in enumerate(row, start=1):
            cell = ws_audit.cell(row=r_i, column=c_i, value=None if pd.isna(val) else val)
            cell.font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            cell.border = CELL_BORDER

    for col_i, w in enumerate([36, 22, 26, 58, 22, 42], start=1):
        ws_audit.column_dimensions[get_column_letter(col_i)].width = w

    # =========================================================================
    # Sheet 4: 03_Star_Schema_&_Dictionary
    # =========================================================================
    ws_dict = wb.create_sheet("03_Star_Schema_&_Dictionary")
    ws_dict.views.sheetView[0].showGridLines = True
    add_banner(
        ws_dict,
        "ARSITEKTUR KIMBALL STAR SCHEMA, DATA DICTIONARY & DAX MEASURES",
        "Dokumentasi desain Data Warehouse Kopi Spesialti (1 Fact Table + 4 Dimension Tables) & formula DAX Power Pivot",
        max_col=6,
    )

    ws_dict.cell(row=4, column=1, value="1. STRUKTUR RELASI STAR SCHEMA & GRAIN").font = Font(name=FONT_NAME, size=11, bold=True, color=NAVY)
    schema_lines = [
        ("Grain Fact Table", "1 baris pada fact_coffee_review = 1 ulasan kopi spesialti unik (review_slug_nk) oleh 1 roaster pada 1 bulan review."),
        ("Fact -> dim_date", "fact_coffee_review[date_key] (Many)  -->  dim_date[date_key] (One)  [Type 0 Static]"),
        ("Fact -> dim_roaster", "fact_coffee_review[roaster_key] (Many)  -->  dim_roaster[roaster_key] (One)  [SCD Type 1]"),
        ("Fact -> dim_origin", "fact_coffee_review[origin_key] (Many)  -->  dim_origin[origin_key] (One)  [SCD Type 1]"),
        ("Fact -> dim_coffee_profile", "fact_coffee_review[coffee_profile_key] (Many)  -->  dim_coffee_profile[coffee_profile_key] (One)  [Junk Dimension]"),
    ]
    for i, (k, v) in enumerate(schema_lines, start=5):
        ws_dict.merge_cells(start_row=i, start_column=2, end_row=i, end_column=6)
        c1 = ws_dict.cell(row=i, column=1, value=k)
        c1.font = Font(name=FONT_NAME, size=10, bold=True)
        c1.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        c1.border = CELL_BORDER
        c2 = ws_dict.cell(row=i, column=2, value=v)
        c2.font = Font(name=FONT_NAME, size=10)
        c2.border = CELL_BORDER

    ws_dict.cell(row=11, column=1, value="2. DATA DICTIONARY STAR SCHEMA").font = Font(name=FONT_NAME, size=11, bold=True, color=NAVY)
    for idx, h in enumerate(["Nama Tabel", "Kolom", "Peran / Kunci", "Tipe Data", "Sifat Measure / SCD", "Deskripsi"], start=1):
        ws_dict.cell(row=12, column=idx, value=h)
    style_header_row(ws_dict, 12, 6, fill_hex=NAVY)

    dict_entries = [
        ("fact_coffee_review", "review_fact_id", "PK (Surrogate)", "INTEGER", "Primary Key", "ID unik baris fakta ulasan kopi"),
        ("fact_coffee_review", "review_slug_nk", "Degenerate Dim", "VARCHAR(180)", "Natural Key", "Slug URL unik ulasan pada CoffeeReview.com"),
        ("fact_coffee_review", "date_key, roaster_key, origin_key, coffee_profile_key", "Foreign Keys", "INTEGER", "FK to Dimensions", "Kunci penghubung ke 4 tabel dimensi Star Schema"),
        ("fact_coffee_review", "review_count, has_price_flag, descriptor_word_count", "Measures", "INTEGER", "Additive (SUM)", "Jumlah review (1), flag ketersediaan harga/100g, jumlah kata deskripsi"),
        ("fact_coffee_review", "rating_score", "Measure", "INTEGER", "Non-Additive (AVG)", "Skor kualitas kopi skala 100 (88–98)"),
        ("fact_coffee_review", "pack_price_usd, pack_weight_grams, price_per_100g_usd", "Measures", "DECIMAL(12,2)", "Non-Additive (AVG)", "Harga & berat kemasan yang telah distandarisasi ke USD per 100 gram"),
        ("dim_date", "date_key, year_month, year, quarter, month_num, month_name, season_label", "Dimension", "INT / VARCHAR", "Type 0 (Static)", "Dimensi waktu bulanan lintas tahun 2026"),
        ("dim_roaster", "roaster_key, roaster_nk, roaster_name, roaster_activity_tier", "Dimension", "INT / VARCHAR", "SCD Type 1", "Profil roaster & kategori keaktifan merilis kopi"),
        ("dim_origin", "origin_key, origin_nk, origin_country, origin_region, is_single_origin_flag", "Dimension", "INT / VARCHAR", "SCD Type 1", "Hierarki kawasan -> negara asal kopi & indikator single-origin"),
        ("dim_coffee_profile", "coffee_profile_key, brew_category, flavor_family, rating_tier, price_tier, price_tier_order", "Junk Dimension", "INT / VARCHAR", "Junk Dimension", "Kombinasi metode seduh, profil rasa, tier rating & segmen harga"),
    ]
    for i, row_vals in enumerate(dict_entries, start=13):
        ws_dict.row_dimensions[i].height = 22
        for c_i, v in enumerate(row_vals, start=1):
            c = ws_dict.cell(row=i, column=c_i, value=v)
            c.font = Font(name=FONT_NAME, size=9.5, color=TEXT_DARK)
            c.border = CELL_BORDER
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws_dict.cell(row=24, column=1, value="3. FORMULA DAX MEASURES (POWER PIVOT / POWER BI)").font = Font(name=FONT_NAME, size=11, bold=True, color=NAVY)
    for idx, h in enumerate(["Nama Measure", "Formula DAX"], start=1):
        ws_dict.cell(row=25, column=idx, value=h)
    style_header_row(ws_dict, 25, 2, fill_hex=TEAL)

    dax_rows = [
        ("Total Reviews", "Total Reviews := SUM(tbl_fact_coffee_review[review_count])"),
        ("Active Roasters", "Active Roasters := DISTINCTCOUNT(tbl_fact_coffee_review[roaster_key])"),
        ("Avg Rating Score", "Avg Rating Score := AVERAGE(tbl_fact_coffee_review[rating_score])"),
        ("Avg Price per 100g (USD)", "Avg Price per 100g (USD) := AVERAGE(tbl_fact_coffee_review[price_per_100g_usd])"),
        ("Single Origin Share", "Single Origin Share := DIVIDE(CALCULATE([Total Reviews], tbl_dim_origin[is_single_origin_flag] = 1), [Total Reviews], 0)"),
        ("Exceptional 95+ Rate", "Exceptional 95+ Rate := DIVIDE(CALCULATE([Total Reviews], tbl_dim_coffee_profile[rating_tier] = \"Exceptional (95+)\"), [Total Reviews], 0)"),
    ]
    for i, (m_name, dax) in enumerate(dax_rows, start=26):
        ws_dict.merge_cells(start_row=i, start_column=2, end_row=i, end_column=6)
        c1 = ws_dict.cell(row=i, column=1, value=m_name)
        c1.font = Font(name=FONT_NAME, size=9.5, bold=True)
        c1.border = CELL_BORDER
        c2 = ws_dict.cell(row=i, column=2, value=dax)
        c2.font = Font(name="Consolas", size=9.5, color=NAVY)
        c2.border = CELL_BORDER

    for i, w in enumerate([26, 36, 18, 16, 22, 50], start=1):
        ws_dict.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # Sheets 5-11: Fact & Dimension Tables + Cleaned & Raw Sample
    # =========================================================================
    write_dataframe_sheet(
        wb,
        "04_Fact_Coffee_Review",
        fact,
        "tbl_fact_coffee_review",
        currency_cols={"pack_price_usd", "price_per_100g_usd"},
        decimal_cols={"pack_weight_grams"},
        int_cols={"review_fact_id", "date_key", "roaster_key", "origin_key", "coffee_profile_key", "review_count", "has_price_flag", "descriptor_word_count", "rating_score"},
    )
    write_dataframe_sheet(
        wb,
        "05_Dim_Date",
        dim_date,
        "tbl_dim_date",
        int_cols={"date_key", "year", "month_num"},
    )
    write_dataframe_sheet(
        wb,
        "05_Dim_Roaster",
        dim_roaster,
        "tbl_dim_roaster",
        int_cols={"roaster_key"},
    )
    write_dataframe_sheet(
        wb,
        "05_Dim_Origin",
        dim_origin,
        "tbl_dim_origin",
        int_cols={"origin_key", "is_single_origin_flag"},
    )
    write_dataframe_sheet(
        wb,
        "05_Dim_Coffee_Profile",
        dim_prof,
        "tbl_dim_coffee_profile",
        int_cols={"coffee_profile_key", "price_tier_order"},
    )
    write_dataframe_sheet(
        wb,
        "06_Dataset_Cleaned",
        df_clean,
        "tbl_dataset_cleaned",
        currency_cols={"pack_price_usd", "price_per_100g_usd"},
        decimal_cols={"pack_weight_grams"},
        int_cols={"is_single_origin_flag", "rating_score", "date_key", "has_price_flag", "price_tier_order", "descriptor_word_count"},
    )
    write_dataframe_sheet(
        wb,
        "07_Dataset_Raw_Sample",
        df_raw_sample,
        "tbl_dataset_raw_sample",
    )

    wb.remove(default_ws)
    wb.save(OUT_XLSX)
    print(f"Successfully generated Coffee Excel BI workbook at: {OUT_XLSX}")


if __name__ == "__main__":
    main()
