"""Build the 10-slide Specialty Coffee PowerPoint presentation.

Generates 6 high-resolution analytical charts from dw_specialty_coffee.sqlite
using matplotlib and assembles output/Presentasi_UAS_Data_Warehouse.pptx.
"""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent.parent
PROCESSED_DIR = BASE_DIR / "data" / "processed"
WAREHOUSE_DIR = BASE_DIR / "data" / "warehouse"
SQLITE_PATH = WAREHOUSE_DIR / "dw_specialty_coffee.sqlite"
CHARTS_DIR = BASE_DIR / "output" / "_charts"
OUT_PPTX = BASE_DIR / "output" / "Presentasi_UAS_Data_Warehouse.pptx"

C_NAVY = RGBColor(0x1B, 0x36, 0x5D)
C_TEAL = RGBColor(0x0F, 0x76, 0x6E)
C_BLUE = RGBColor(0x2B, 0x5B, 0x84)
C_LIGHT_BG = RGBColor(0xF4, 0xF7, 0xFA)
C_CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)
C_BORDER = RGBColor(0xD0, 0xD7, 0xDE)
C_TEXT = RGBColor(0x1F, 0x29, 0x37)
C_MUTED = RGBColor(0x4B, 0x55, 0x63)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_GOLD = RGBColor(0xB4, 0x53, 0x09)
C_LIGHT_BLUE = RGBColor(0xE8, 0xF0, 0xFE)

HEX_NAVY = "#1B365D"
HEX_TEAL = "#0F766E"
HEX_BLUE = "#2B5B84"
HEX_AMBER = "#B45309"


def generate_charts(conn: sqlite3.Connection) -> dict[str, Path]:
    """Generate 6 high-resolution matplotlib charts from SQLite DW."""
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    plt.rcParams["axes.edgecolor"] = "#CBD5E1"
    plt.rcParams["axes.linewidth"] = 0.8

    paths: dict[str, Path] = {}

    # 1. Top 10 Origins (RM 1)
    df_orig = pd.read_sql_query(
        """
        SELECT o.origin_country, COUNT(*) AS reviews, ROUND(AVG(f.rating_score), 2) AS avg_r
        FROM fact_coffee_review f
        JOIN dim_origin o ON f.origin_key = o.origin_key
        GROUP BY o.origin_country
        ORDER BY reviews DESC
        LIMIT 10
        """,
        conn,
    ).iloc[::-1]
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    colors = [HEX_TEAL if c == df_orig["reviews"].max() else HEX_NAVY for c in df_orig["reviews"]]
    bars = ax.barh(df_orig["origin_country"], df_orig["reviews"], color=colors, height=0.64)
    ax.set_title("Top 10 Origin Kopi Spesialti (n=499)", fontsize=11.5, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.set_xlabel("Jumlah Ulasan", fontsize=9.5, color="#334155")
    ax.set_xlim(0, df_orig["reviews"].max() * 1.38)
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=8.6)
    for b, ar in zip(bars, df_orig["avg_r"]):
        w = b.get_width()
        ax.text(w + 1.5, b.get_y() + b.get_height() / 2, f"{int(w)} (skor {ar})", va="center", fontsize=8.2, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    p1 = CHARTS_DIR / "coffee_chart1_origin.png"
    fig.savefig(p1)
    plt.close(fig)
    paths["origin"] = p1

    # 2. Monthly Release & Avg Rating Trend (RM 2)
    df_m = pd.read_sql_query(
        """
        SELECT d.year_month, COUNT(*) AS reviews, ROUND(AVG(f.price_per_100g_usd), 2) AS avg_p
        FROM fact_coffee_review f
        JOIN dim_date d ON f.date_key = d.date_key
        GROUP BY d.year_month
        ORDER BY d.year_month ASC
        """,
        conn,
    )
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    x_idx = range(len(df_m))
    ax.plot(x_idx, df_m["reviews"], color=HEX_TEAL, linewidth=2.4, marker="o", markersize=6, label="Jumlah Review")
    ax.fill_between(x_idx, df_m["reviews"], color=HEX_TEAL, alpha=0.14)
    ax.set_title("Tren Bulanan Publikasi Review Kopi (2026)", fontsize=11.5, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.set_ylabel("Jumlah Ulasan", fontsize=9.5, color="#334155")
    ax.set_xticks(list(x_idx))
    ax.set_xticklabels([ym[2:] for ym in df_m["year_month"]], rotation=35, ha="right", fontsize=8.3)
    ax.set_ylim(0, df_m["reviews"].max() * 1.18)
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    for xi, val in zip(x_idx, df_m["reviews"]):
        ax.text(xi, val + 2.5, f"{int(val)}", ha="center", fontsize=8.2, fontweight="bold", color=HEX_NAVY)
    fig.tight_layout()
    p2 = CHARTS_DIR / "coffee_chart2_trend.png"
    fig.savefig(p2)
    plt.close(fig)
    paths["trend"] = p2

    # 3. Avg Price/100g by Rating Tier (RM 3a)
    df_tier = pd.read_sql_query(
        """
        SELECT p.rating_tier, COUNT(*) AS cnt, ROUND(AVG(f.price_per_100g_usd), 2) AS avg_p
        FROM fact_coffee_review f
        JOIN dim_coffee_profile p ON f.coffee_profile_key = p.coffee_profile_key
        GROUP BY p.rating_tier
        ORDER BY avg_p ASC
        """,
        conn,
    )
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    bars = ax.barh(df_tier["rating_tier"], df_tier["avg_p"], color=HEX_BLUE, height=0.58)
    ax.set_title("Rata-rata Harga USD/100g per Rating Tier", fontsize=11.5, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(0, df_tier["avg_p"].max() * 1.38)
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=8.8)
    for b, cnt in zip(bars, df_tier["cnt"]):
        w = b.get_width()
        ax.text(w + 0.5, b.get_y() + b.get_height() / 2, f"${w:.2f} ({cnt} kopi)", va="center", fontsize=8.3, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    p3 = CHARTS_DIR / "coffee_chart3_tier_price.png"
    fig.savefig(p3)
    plt.close(fig)
    paths["tier_price"] = p3

    # 4. Avg Price/100g by Top Origin (RM 3b)
    df_op = pd.read_sql_query(
        """
        SELECT o.origin_country, ROUND(AVG(f.price_per_100g_usd), 2) AS avg_p, ROUND(AVG(f.rating_score), 2) AS avg_r
        FROM fact_coffee_review f
        JOIN dim_origin o ON f.origin_key = o.origin_key
        WHERE f.has_price_flag = 1
        GROUP BY o.origin_country
        HAVING COUNT(*) >= 10
        ORDER BY avg_p ASC
        """,
        conn,
    )
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    bars = ax.barh(df_op["origin_country"], df_op["avg_p"], color=HEX_TEAL, height=0.62)
    ax.set_title("Harga Rata-rata USD/100g (Origin >= 10 Review)", fontsize=11.2, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(0, df_op["avg_p"].max() * 1.34)
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=8.5)
    for b, ar in zip(bars, df_op["avg_r"]):
        w = b.get_width()
        ax.text(w + 1.0, b.get_y() + b.get_height() / 2, f"${w:.2f} ({ar})", va="center", fontsize=8.1, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    p4 = CHARTS_DIR / "coffee_chart4_origin_price.png"
    fig.savefig(p4)
    plt.close(fig)
    paths["origin_price"] = p4

    # 5. Top 10 Roasters (RM 4)
    df_roast = pd.read_sql_query(
        """
        SELECT r.roaster_name, COUNT(*) AS reviews, ROUND(AVG(f.rating_score), 1) AS avg_r
        FROM fact_coffee_review f
        JOIN dim_roaster r ON f.roaster_key = r.roaster_key
        GROUP BY r.roaster_name
        ORDER BY reviews DESC, avg_r DESC
        LIMIT 10
        """,
        conn,
    ).iloc[::-1]
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    bars = ax.barh(df_roast["roaster_name"], df_roast["reviews"], color=HEX_NAVY, height=0.62)
    ax.set_title("Top 10 Roaster Paling Aktif (RM 4)", fontsize=11.5, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.set_xlabel("Jumlah Ulasan", fontsize=9.5, color="#334155")
    ax.set_xlim(0, df_roast["reviews"].max() * 1.34)
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=8.4)
    for b, ar in zip(bars, df_roast["avg_r"]):
        w = b.get_width()
        ax.text(w + 0.6, b.get_y() + b.get_height() / 2, f"{int(w)} (avg {ar})", va="center", fontsize=8.1, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    p5 = CHARTS_DIR / "coffee_chart5_roasters.png"
    fig.savefig(p5)
    plt.close(fig)
    paths["roasters"] = p5

    # 6. Flavor Family Share & Avg Rating (RM 5)
    df_flv = pd.read_sql_query(
        """
        SELECT p.flavor_family, COUNT(*) AS reviews, ROUND(AVG(f.rating_score), 2) AS avg_r
        FROM fact_coffee_review f
        JOIN dim_coffee_profile p ON f.coffee_profile_key = p.coffee_profile_key
        GROUP BY p.flavor_family
        ORDER BY reviews ASC
        """,
        conn,
    )
    fig, ax = plt.subplots(figsize=(6.4, 4.2), dpi=220)
    bars = ax.barh(df_flv["flavor_family"], df_flv["reviews"], color=HEX_AMBER, height=0.58)
    ax.set_title("Distribusi Profil Rasa (Flavor Family) Kopi (RM 5)", fontsize=11.2, fontweight="bold", color=HEX_NAVY, pad=10)
    ax.set_xlabel("Jumlah Ulasan", fontsize=9.5, color="#334155")
    ax.set_xlim(0, df_flv["reviews"].max() * 1.42)
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=8.6)
    for b, ar in zip(bars, df_flv["avg_r"]):
        w = b.get_width()
        ax.text(w + 4, b.get_y() + b.get_height() / 2, f"{int(w)} ({w/499*100:.1f}%, {ar})", va="center", fontsize=8.1, color="#1E293B", fontweight="bold")
    fig.tight_layout()
    p6 = CHARTS_DIR / "coffee_chart6_flavor.png"
    fig.savefig(p6)
    plt.close(fig)
    paths["flavor"] = p6

    return paths


def set_slide_bg(slide, color: RGBColor) -> None:
    """Set solid background color on a slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, title: str, subtitle: str, slide_num: int) -> None:
    """Add consistent header bar and footer slide number."""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_NAVY
    bar.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.05), Inches(13.333), Inches(0.06))
    accent.fill.solid()
    accent.fill.fore_color.rgb = C_TEAL
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.14), Inches(11.8), Inches(0.85))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = title
    p1.font.name = "Calibri"
    p1.font.size = Pt(22)
    p1.font.bold = True
    p1.font.color.rgb = C_WHITE

    p2 = tf.add_paragraph()
    p2.text = subtitle
    p2.font.name = "Calibri"
    p2.font.size = Pt(12)
    p2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    ft = slide.shapes.add_textbox(Inches(0.55), Inches(7.12), Inches(12.2), Inches(0.3))
    ftf = ft.text_frame
    fp = ftf.paragraphs[0]
    fp.text = f"Project UAS Data Warehouse | Prodi Bisnis Digital — Semester 4   |   Slide {slide_num} / 10"
    fp.alignment = PP_ALIGN.RIGHT
    fp.font.name = "Calibri"
    fp.font.size = Pt(9.5)
    fp.font.color.rgb = C_MUTED


def add_card(slide, left: float, top: float, width: float, height: float, title: str, bullets: list[str], title_color: RGBColor = C_NAVY) -> None:
    """Add a clean white card with bullet items."""
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.adjustments[0] = 0.03
    card.fill.solid()
    card.fill.fore_color.rgb = C_CARD_BG
    card.line.color.rgb = C_BORDER
    card.line.width = Pt(1)

    tb = slide.shapes.add_textbox(Inches(left + 0.2), Inches(top + 0.14), Inches(width - 0.4), Inches(height - 0.25))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.name = "Calibri"
    p0.font.size = Pt(13.5)
    p0.font.bold = True
    p0.font.color.rgb = title_color
    p0.space_after = Pt(6)

    for b in bullets:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.name = "Calibri"
        p.font.size = Pt(11.2)
        p.font.color.rgb = C_TEXT
        p.space_after = Pt(4)


def add_kpi_badge(slide, left: float, top: float, width: float, value: str, label: str, accent: RGBColor = C_TEAL) -> None:
    """Add a compact KPI highlight box."""
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(1.0))
    box.adjustments[0] = 0.08
    box.fill.solid()
    box.fill.fore_color.rgb = C_CARD_BG
    box.line.color.rgb = accent
    box.line.width = Pt(1.5)

    tb = slide.shapes.add_textbox(Inches(left + 0.1), Inches(top + 0.1), Inches(width - 0.2), Inches(0.85))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = value
    p1.alignment = PP_ALIGN.CENTER
    p1.font.name = "Calibri"
    p1.font.size = Pt(21)
    p1.font.bold = True
    p1.font.color.rgb = C_NAVY

    p2 = tf.add_paragraph()
    p2.text = label
    p2.alignment = PP_ALIGN.CENTER
    p2.font.name = "Calibri"
    p2.font.size = Pt(9.5)
    p2.font.color.rgb = C_MUTED


def main() -> None:
    """Build 10-slide Specialty Coffee PowerPoint presentation."""
    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    cleaning_report = json.loads((PROCESSED_DIR / "cleaning_report.json").read_text(encoding="utf-8"))
    cs = cleaning_report["cleaning_summary"]
    rp = cleaning_report["raw_profile"]

    conn = sqlite3.connect(SQLITE_PATH)
    charts = generate_charts(conn)
    conn.close()

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # Slide 1: Cover
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, C_NAVY)
    stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.35), Inches(7.5))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = C_TEAL
    stripe.line.fill.background()

    tb = s1.shapes.add_textbox(Inches(1.0), Inches(1.4), Inches(11.4), Inches(4.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p_tag = tf.paragraphs[0]
    p_tag.text = "PROJECT UAS MATA KULIAH DATA WAREHOUSE"
    p_tag.font.name = "Calibri"
    p_tag.font.size = Pt(14)
    p_tag.font.bold = True
    p_tag.font.color.rgb = RGBColor(0x5E, 0xEA, 0xD4)
    p_tag.space_after = Pt(14)

    p_title = tf.add_paragraph()
    p_title.text = "Perancangan Data Warehouse & Analisis Business Intelligence\nPasar, Kualitas & Harga Specialty Coffee Global"
    p_title.font.name = "Calibri"
    p_title.font.size = Pt(32)
    p_title.font.bold = True
    p_title.font.color.rgb = C_WHITE
    p_title.space_after = Pt(18)

    p_sub = tf.add_paragraph()
    p_sub.text = (
        "HTML Scraping (CoffeeReview.com) → Data Cleaning & ETL → Kimball Star Schema (SQLite) → Excel Modern BI\n\n"
        "Program Studi: Bisnis Digital (Semester 4)\n"
        "Dosen Pengampu: Eka Yuniar, S.Kom., MMSI\n"
        "Tanggal Pengumpulan: 8 Desember 2026\n"
        "Disusun oleh: [Nama Lengkap Mahasiswa / NIM]"
    )
    p_sub.font.name = "Calibri"
    p_sub.font.size = Pt(14.5)
    p_sub.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # =========================================================================
    # Slide 2: Latar Belakang & Strategi Web Scraping
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, C_LIGHT_BG)
    add_header(s2, "Latar Belakang & Strategi Web Scraping", "Akuisisi data ulasan kopi spesialti global secara HTML scraping (syarat minimum >= 250 data)", 2)

    add_kpi_badge(s2, 0.55, 1.35, 2.85, f"{cs['raw_rows']:,}", "Total Data Mentah (Raw)", C_NAVY)
    add_kpi_badge(s2, 3.65, 1.35, 2.85, f"{cs['clean_rows']:,}", "Data Bersih Warehouse (>= 250)", C_TEAL)
    add_kpi_badge(s2, 6.75, 1.35, 2.85, f"{cs['unique_roasters']:,}", "Roaster Aktif Unik", C_BLUE)
    add_kpi_badge(s2, 9.85, 1.35, 2.93, f"{cs['unique_months']}", "Bulan Publikasi (Feb–Des 2026)", C_GOLD)

    add_card(
        s2, 0.55, 2.6, 5.9, 4.2,
        "1. Relevansi Industri Kopi bagi Bisnis Digital",
        [
            "Pasar specialty coffee global bergantung pada positioning kualitas (skor cupping), narasi asal biji (single-origin), dan strategi harga per gram/ons.",
            "Memiliki dimensi analitis lengkap (waktu rilis, roaster, negara asal, metode seduh, profil rasa, rating & harga) untuk Kimball Star Schema.",
            "Mengandung noise dunia nyata: 7 mata uang campuran, satuan ounces vs grams, serta format kapsul/pod yang ideal untuk demonstrasi Data Cleaning.",
        ],
    )
    add_card(
        s2, 6.75, 2.6, 6.03, 4.2,
        "2. Teknik Scraping HTML (01_scrape_data.py)",
        [
            "Target: https://www.coffeereview.com/review/ (pagination halaman 1 s.d. 25, 20 review/halaman).",
            "Teknologi: Python requests + BeautifulSoup4 (lxml) dengan delay sopan 0.45s dan exponential retry backoff.",
            "Ekstraksi selektor HTML div.review-template -> skor, nama roaster, judul kopi, tanggal ulasan, harga mentah, dan teks Blind Assessment.",
            "Total terakuisisi: 500 ulasan mentah tersimpan utuh di data/raw/dataset_raw.csv.",
        ],
        title_color=C_TEAL,
    )

    # =========================================================================
    # Slide 3: Rumusan Masalah & Pemetaan OLAP
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, C_LIGHT_BG)
    add_header(s3, "Rumusan Masalah Bisnis & Pemetaan OLAP", "Menghubungkan pertanyaan strategis industri kopi dengan operasi Data Warehouse & DAX", 3)

    rows_data = [
        ["No", "Rumusan Masalah", "Operasi OLAP", "KPI / DAX Measure", "Visualisasi"],
        ["1", "Origin & kawasan mana yang mendominasi pasar serta meraih skor tertinggi?", "Roll-up & Drill-down\n(region -> country)", "Total Reviews,\nAvg Rating Score", "Top 10 Horizontal Bar\n& Tabel OLAP"],
        ["2", "Bagaimana tren jumlah rilis, skor kualitas & harga kopi antar bulan di 2026?", "Roll-up & Slice\n(year -> quarter -> month)", "Total Reviews, Avg Rating,\nAvg Price/100g", "Line Trend Chart\n(Feb–Des 2026)"],
        ["3", "Apakah skor rating lebih tinggi berbanding lurus dengan harga USD/100g?", "Dice\n(rating_tier x price_tier)", "Avg Price per 100g (USD),\nExceptional 95+ Rate", "Column Chart Rating Tier\n& Origin Price"],
        ["4", "Roaster mana yang paling aktif merilis kopi & bagaimana positioning harganya?", "Drill-down & Dice\n(tier -> roaster x price)", "Active Roasters,\nTotal Reviews", "Top 10 Roasters\nHorizontal Bar"],
        ["5", "Profil rasa (flavor family) & metode seduh apa yang mendominasi segmen premium?", "Slice & Pivot\n(flavor x brew_category)", "Total Reviews, Avg Rating,\nSingle Origin Share", "Flavor Bar &\nDoughnut Chart"],
    ]

    tbl = s3.shapes.add_table(len(rows_data), 5, Inches(0.55), Inches(1.4), Inches(12.23), Inches(5.4)).table
    for idx, w in enumerate([0.6, 4.4, 2.5, 2.63, 2.1]):
        tbl.columns[idx].width = Inches(w)

    for r_i, row in enumerate(rows_data):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_NAVY if r_i == 0 else (C_CARD_BG if r_i % 2 == 1 else C_LIGHT_BLUE)
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = "Calibri"
            p.font.size = Pt(11 if r_i > 0 else 11.5)
            p.font.bold = r_i == 0 or c_i == 0
            p.font.color.rgb = C_WHITE if r_i == 0 else C_TEXT
            p.alignment = PP_ALIGN.CENTER if c_i == 0 else PP_ALIGN.LEFT

    # =========================================================================
    # Slide 4: Pipeline ETL & Audit Data Cleaning
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, C_LIGHT_BG)
    add_header(s4, "Pipeline ETL: Data Cleaning & Standarisasi Harga", "Normalisasi multi-mata uang & multi-satuan berat menjadi metrik standar USD/100g", 4)

    audit_tbl_data = [
        ["Aspek Kualitas Data", "Sebelum (Raw)", "Sesudah (Clean)", "Transformasi ETL (02_clean_and_etl.py)"],
        ["Total Baris Ulasan Kopi", f"{rp['raw_total_rows']:,}", f"{cs['clean_rows']:,}", "Deduplikasi slug & (roaster + coffee_name) -> keep latest"],
        ["Baris Duplikat (Quarantine)", "-", f"{cs['rejected_rows']:,}", "Dikarantina ke data/processed/rejected_rows.csv"],
        ["Harga Non-USD (7 Mata Uang)", f"{rp['raw_non_usd_prices']:,}", "0", "Konversi FX dari NT$, Kč, £, SGD, AU$, HK$ -> USD"],
        ["Satuan Berat Campuran", f"{rp['raw_ounce_units']:,} oz / {rp['raw_gram_units']:,} g", f"{cs['price_normalized_count']:,} (USD/100g)", "Konversi ke gram, hitung price_per_100g_usd & perbaiki typo '$70/00'"],
        ["Format Kapsul / Pod", f"{rp['raw_capsule_or_pod_prices']:,}", "Ditandai (Flag=0)", "Dipisahkan ke brew_category='Capsule / Pod' agar rata-rata/100g valid"],
        ["Ekstraksi Negara Asal (Origin)", "Teks tak terstruktur", f"{cs['unique_origins']:,} origin", "Regex parsing 24 origin (Colombia, Ethiopia, Indonesia, Panama, dll.)"],
    ]

    t4 = s4.shapes.add_table(len(audit_tbl_data), 4, Inches(0.55), Inches(1.4), Inches(12.23), Inches(4.15)).table
    for idx, w in enumerate([2.8, 1.9, 1.9, 5.63]):
        t4.columns[idx].width = Inches(w)
    for r_i, row in enumerate(audit_tbl_data):
        for c_i, val in enumerate(row):
            cell = t4.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_TEAL if r_i == 0 else (C_CARD_BG if r_i % 2 == 1 else C_LIGHT_BLUE)
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = "Calibri"
            p.font.size = Pt(11)
            p.font.bold = r_i == 0 or c_i == 0
            p.font.color.rgb = C_WHITE if r_i == 0 else C_TEXT
            p.alignment = PP_ALIGN.CENTER if c_i in (1, 2) else PP_ALIGN.LEFT

    add_card(
        s4, 0.55, 5.8, 12.23, 1.15,
        "Validasi Otomatis (03_verify_warehouse.py) — 100% Lulus",
        [
            "499 baris bersih (>= 250), 0 duplikat natural key, 0 orphan foreign keys, rekonsiliasi total rating & harga/100g ($7,526.33) identik, dan PRAGMA foreign_key_check SQLite = OK.",
        ],
    )

    # =========================================================================
    # Slide 5: Arsitektur Data Warehouse (Kimball Star Schema)
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, C_LIGHT_BG)
    add_header(s5, "Arsitektur Data Warehouse: Kimball Star Schema", "1 Event Fact Table dikelilingi 4 Dimension Tables (dw_specialty_coffee.sqlite)", 5)

    fact_box = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.3), Inches(2.2), Inches(4.73), Inches(3.4))
    fact_box.adjustments[0] = 0.04
    fact_box.fill.solid()
    fact_box.fill.fore_color.rgb = C_NAVY
    fact_box.line.color.rgb = C_TEAL
    fact_box.line.width = Pt(2)
    ftf = fact_box.text_frame
    ftf.word_wrap = True
    fp0 = ftf.paragraphs[0]
    fp0.text = "FACT_COFFEE_REVIEW (499 rows)"
    fp0.alignment = PP_ALIGN.CENTER
    fp0.font.name = "Calibri"
    fp0.font.size = Pt(14)
    fp0.font.bold = True
    fp0.font.color.rgb = RGBColor(0x5E, 0xEA, 0xD4)
    fp0.space_after = Pt(8)
    for line in [
        "PK: review_fact_id | DD: review_slug_nk",
        "FK: date_key, roaster_key,",
        "    origin_key, coffee_profile_key",
        "Additive: review_count (1),",
        "    has_price_flag, descriptor_word_count",
        "Non-Additive: rating_score,",
        "    pack_price_usd, pack_weight_grams,",
        "    price_per_100g_usd",
    ]:
        p = ftf.add_paragraph()
        p.text = line
        p.font.name = "Consolas"
        p.font.size = Pt(9.8)
        p.font.color.rgb = C_WHITE

    dims_cards = [
        (0.55, 1.6, 3.45, 2.25, "DIM_DATE (11 rows | Type 0)", ["date_key (YYYYMM01), year_month", "year, quarter, month_name", "season_label (Q1–Q4)"]),
        (0.55, 4.15, 3.45, 2.35, "DIM_ROASTER (148 rows | SCD 1)", ["roaster_key, roaster_nk, roaster_name", "roaster_activity_tier (4 level)", "High-Volume (10+) hingga Single (1)"]),
        (9.33, 1.6, 3.45, 2.25, "DIM_ORIGIN (24 rows | SCD 1)", ["origin_key, origin_country", "origin_region (Hierarki Roll-up)", "is_single_origin_flag (0/1)"]),
        (9.33, 4.15, 3.45, 2.35, "DIM_COFFEE_PROFILE (84 | Junk Dim)", ["brew_category & flavor_family", "rating_tier (4 level)", "price_tier & price_tier_order (0–4)"]),
    ]
    for l, t, w, h, tit, buls in dims_cards:
        add_card(s5, l, t, w, h, tit, buls, title_color=C_TEAL)

    gb = s5.shapes.add_textbox(Inches(4.0), Inches(5.8), Inches(5.3), Inches(0.95))
    gtf = gb.text_frame
    gtf.word_wrap = True
    gp = gtf.paragraphs[0]
    gp.text = "Grain Eksplisit: 1 baris fakta = 1 ulasan kopi spesialti unik (review_slug_nk) oleh 1 roaster pada 1 bulan publikasi."
    gp.alignment = PP_ALIGN.CENTER
    gp.font.name = "Calibri"
    gp.font.size = Pt(11)
    gp.font.bold = True
    gp.font.color.rgb = C_NAVY

    # =========================================================================
    # Slide 6: Hasil Analisis 1 & 2 (Origin & Tren Bulanan)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, C_LIGHT_BG)
    add_header(s6, "Hasil Analisis 1 & 2: Peta Origin & Tren Rilis Bulanan", "Menjawab Rumusan Masalah 1 (Roll-up/Drill-down Origin) & Rumusan Masalah 2 (Time-series)", 6)

    s6.shapes.add_picture(str(charts["origin"]), Inches(0.55), Inches(1.35), width=Inches(6.05))
    s6.shapes.add_picture(str(charts["trend"]), Inches(6.75), Inches(1.35), width=Inches(6.05))

    add_card(
        s6, 0.55, 5.45, 6.05, 1.5,
        "Insight Utama RM 1 — Dominasi Amerika Latin & Afrika",
        [
            "Colombia tertinggi (104 ulasan / 20.8%, skor 94.22) diikuti Ethiopia (75 / 15.0%, skor 94.20) dan Kenya (34 / 6.8%, skor 94.50).",
            "Panama meraih skor rata-rata tertinggi (95.54), sementara Indonesia mencatat skor 93.50 (12 kopi) dengan harga sangat kompetitif ($7.55/100g).",
        ],
    )
    add_card(
        s6, 6.75, 5.45, 6.05, 1.5,
        "Insight Utama RM 2 — Lonjakan Rilis Q3–Q4",
        [
            "Aktivitas rilis ulasan memuncak pada September 2026 (97 ulasan), Agustus (78), dan November (74).",
            "Rata-rata skor kualitas stabil tinggi sepanjang tahun (93.56 – 94.47), sementara rata-rata harga berfluktuasi antara $8.51 – $20.44/100g.",
        ],
        title_color=C_TEAL,
    )

    # =========================================================================
    # Slide 7: Hasil Analisis 3 (Korelasi Rating vs Harga/100g)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, C_LIGHT_BG)
    add_header(s7, "Hasil Analisis 3: Korelasi Kualitas (Rating) & Harga USD/100g", "Menjawab Rumusan Masalah 3 (Dice: rating_tier x origin_country)", 7)

    s7.shapes.add_picture(str(charts["tier_price"]), Inches(0.55), Inches(1.35), width=Inches(6.05))
    s7.shapes.add_picture(str(charts["origin_price"]), Inches(6.75), Inches(1.35), width=Inches(6.05))

    add_card(
        s7, 0.55, 5.45, 12.25, 1.5,
        "Insight Utama RM 3 — Kualitas 95+ Memberi Pricing Power Hampir 2x Lipat",
        [
            "Korelasi positif kuat: kopi Exceptional (95+) rata-rata dibanderol $21.83/100g (203 kopi), hampir 2x lebih mahal dari tier Outstanding (93-94) sebesar $10.94/100g dan Very Good (90-92) sebesar $8.94/100g.",
            "Berdasarkan origin: Panama ($66.54/100g, skor 95.54) dan Hawaii ($39.98/100g, skor 94.87) memimpin segmen ultra-premium, sedangkan Indonesia ($7.55/100g) & Kenya ($8.58/100g) unggul dari sisi value-for-money.",
        ],
    )

    # =========================================================================
    # Slide 8: Hasil Analisis 4 & 5 (Top Roasters & Flavor Family)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, C_LIGHT_BG)
    add_header(s8, "Hasil Analisis 4 & 5: Positioning Roaster & Profil Rasa", "Menjawab Rumusan Masalah 4 (Drill-down Roaster) & Rumusan Masalah 5 (Flavor Intelligence)", 8)

    s8.shapes.add_picture(str(charts["roasters"]), Inches(0.55), Inches(1.35), width=Inches(6.05))
    s8.shapes.add_picture(str(charts["flavor"]), Inches(6.75), Inches(1.35), width=Inches(6.05))

    add_card(
        s8, 0.55, 5.45, 6.05, 1.5,
        "Insight Utama RM 4 — Strategi Roaster Aktif",
        [
            "10 dari 148 roaster masuk tier High-Volume (10+): JBC Coffee Roasters tertinggi (48 review, skor 94.75, $10.08/100g) unggul sebagai Value Quality Leader.",
            "Paradise Roasters (27 review, skor 95.07, $60.15/100g) mendominasi segmen Ultra-Reserve.",
        ],
    )
    add_card(
        s8, 6.75, 5.45, 6.05, 1.5,
        "Insight Utama RM 5 — Dominasi Fruity & Floral",
        [
            "Profil Fruity & Berry menguasai 56.9% pasar (284 review, skor 94.31), sementara Floral & Tea-Like (18.8%) meraih skor tertinggi (94.66) dan harga premium ($22.88/100g).",
            "Metode Filter / Pour-Over mendominasi 87.2% ulasan (435 kopi).",
        ],
        title_color=C_TEAL,
    )

    # =========================================================================
    # Slide 9: Kesimpulan & Rekomendasi Bisnis Digital
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, C_LIGHT_BG)
    add_header(s9, "Kesimpulan & Rekomendasi Strategis Bisnis Digital", "Transformasi insight Data Warehouse menjadi keputusan bisnis industri kopi", 9)

    add_card(
        s9, 0.55, 1.4, 6.0, 5.5,
        "5 Kesimpulan Kunci Berbasis Data",
        [
            "Colombia (20.8%) dan Ethiopia (15.0%) mendominasi volume, sementara Panama mencatat rating tertinggi (95.54) dan Indonesia mencatat value terbaik ($7.55/100g pada skor 93.50).",
            "Rilis produk kopi spesialti memuncak pada Q3–Q4 (September: 97 review; November: 74 review).",
            "Skor rating >= 95 memberi premi harga hampir 2x lipat ($21.83/100g vs $10.94/100g pada tier 93–94).",
            "Dari 148 roaster, 10 roaster High-Volume memiliki strategi kontras: JBC Coffee ($10.08/100g) vs Paradise Roasters ($60.15/100g).",
            "Profil rasa Fruity & Berry menguasai 56.9% pasar, sedangkan Floral & Tea-Like meraih skor tertinggi (94.66).",
        ],
    )
    add_card(
        s9, 6.78, 1.4, 6.0, 5.5,
        "Rekomendasi untuk Bisnis Digital & Roastery",
        [
            "E-Commerce & Katalog Kopi: Kelompokkan filter rekomendasi berdasarkan Flavor Family (Fruity, Floral, Chocolate) serta tampilkan harga terstandarisasi per 100g agar perbandingan adil bagi pembeli.",
            "Peluang Ekspor & Roastery Indonesia: Angkat narasi Single-Origin Nusantara (skor 93.5) dengan harga kompetitif untuk menembus segmen Mid-Premium ($5–$10/100g) yang menyerap 57.5% pasar.",
            "Strategi Peluncuran Mikro-Lot: Jadwalkan rilis varian edisi terbatas di periode Agustus–November saat minat ulasan dan pembelian musiman sedang tinggi.",
            "Pengembangan DW Lanjutan: Integrasikan scraping harga ritel lokal Indonesia (Tokopedia/Shopee) untuk analisis benchmark global vs domestik.",
        ],
        title_color=C_TEAL,
    )

    # =========================================================================
    # Slide 10: Penutup & Deliverables
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, C_NAVY)
    add_card(
        s10, 0.8, 1.15, 11.73, 4.9,
        "Ringkasan Artefak Project UAS Data Warehouse (Specialty Coffee)",
        [
            "Repository GitHub (Public): [Tempel Link GitHub Anda di sini]",
            "Dataset & Warehouse: data/raw/dataset_raw.csv (500), data/processed/dataset_cleaned.csv (499), data/warehouse/*.csv & dw_specialty_coffee.sqlite",
            "Script Reproducible: src/01_scrape_data.py, 02_clean_and_etl.py, 03_verify_warehouse.py, 04_build_excel_bi.py, 05_build_ppt.py",
            "File Excel Analisis Power BI: output/Analisis_Data_Warehouse_BI.xlsx (Dashboard KPI, 6 Chart, Tabel OLAP, Star Schema, Data Dictionary & DAX)",
            "File Presentasi: output/Presentasi_UAS_Data_Warehouse.pptx",
            "Video Presentasi YouTube: [Tempel Link YouTube Anda di sini]",
        ],
    )

    end_tb = s10.shapes.add_textbox(Inches(0.8), Inches(6.25), Inches(11.73), Inches(0.8))
    etf = end_tb.text_frame
    ep = etf.paragraphs[0]
    ep.text = "Terima Kasih — Selamat Menikmati Demo Dashboard & Analisis Kopi Spesialti"
    ep.alignment = PP_ALIGN.CENTER
    ep.font.name = "Calibri"
    ep.font.size = Pt(20)
    ep.font.bold = True
    ep.font.color.rgb = RGBColor(0x5E, 0xEA, 0xD4)

    prs.save(OUT_PPTX)
    print(f"Successfully generated Specialty Coffee PowerPoint at: {OUT_PPTX}")


if __name__ == "__main__":
    main()
