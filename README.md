<div align="center">

# ☕ Project UAS Data Warehouse — Specialty Coffee Analytics

**Perancangan Data Warehouse (Kimball Star Schema) & Analisis Business Intelligence Pasar, Kualitas, dan Harga Specialty Coffee Global**

![Python](https://img.shields.io/badge/Python-3.11+-1B365D?style=for-the-badge&logo=python&logoColor=white)
![SQLite](https://img.shields.io/badge/SQLite-Kimball_Star_Schema-0F766E?style=for-the-badge&logo=sqlite&logoColor=white)
![Excel BI](https://img.shields.io/badge/Excel_BI-Power_Pivot_&_DAX-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Web Scraping](https://img.shields.io/badge/Scraping-BeautifulSoup4-2B5B84?style=for-the-badge)
![Dataset](<https://img.shields.io/badge/Clean_Records-499_(Min._250)-B45309?style=for-the-badge>)

[Akses Cepat Penilaian](#-akses-cepat-deliverables-penilaian-dosen) •
[Arsitektur & Star Schema](#-arsitektur-etl--kimball-star-schema) •
[Audit Data Cleaning](#-audit-kualitas-data-before-vs-after) •
[Temuan & OLAP](#-rumusan-masalah-olap--temuan-utama) •
[Cara Menjalankan](#%EF%B8%8F-cara-menjalankan-ulang-pipeline)

</div>

---

## 📋 Identitas Proyek Akademik

| Keterangan               | Detail                                                                                                           |
| :----------------------- | :--------------------------------------------------------------------------------------------------------------- |
| **Mata Kuliah**          | Data Warehouse                                                                                                   |
| **Program Studi**        | Bisnis Digital — Semester 5                                                                                      |
| **Dosen Pengampu**       | Eka Yuniar, S.Kom., MMSI                                                                                         |
| **Mahasiswa**            | `Fatimah Azzahra` (`NIM: E42241976`)                                                                             |
| **Tanggal Pengumpulan**  | 8 Desember 2026                                                                                                  |
| **Sumber Data Scraping** | [CoffeeReview.com](https://www.coffeereview.com/review/) (25 halaman ulasan kopi spesialti global, Feb–Des 2026) |

---

## 📂 Akses Cepat Deliverables (Penilaian Dosen)

Seluruh komponen tugas yang dipersyaratkan pada soal UAS dapat diakses langsung melalui tautan berikut:

| Komponen Tugas                           | Lokasi File / Tautan                                                                     | Keterangan                                                                           |
| :--------------------------------------- | :--------------------------------------------------------------------------------------- | :----------------------------------------------------------------------------------- |
| **1. Dataset Mentah (Raw)**              | [`data/raw/dataset_raw.csv`](data/raw/dataset_raw.csv)                                   | **500** baris hasil _HTML web scraping_ sebelum pembersihan                          |
| **2. Dataset Bersih (Cleaned)**          | [`data/processed/dataset_cleaned.csv`](data/processed/dataset_cleaned.csv)               | **499** baris bersih unik (`>= 250` syarat minimum terpenuhi)                        |
| **3. Data Warehouse (SQLite & CSV)**     | [`data/warehouse/dw_specialty_coffee.sqlite`](data/warehouse/dw_specialty_coffee.sqlite) | Database Star Schema ([`sql/schema.sql`](sql/schema.sql)) + tabel `fact` & `dim` CSV |
| **4. File Excel Analisis Power BI**      | [`output/Analisis_Data_Warehouse_BI.xlsx`](output/Analisis_Data_Warehouse_BI.xlsx)       | 11 worksheet: Dashboard KPI, 6 Grafik, 6 Tabel OLAP, Data Dictionary & DAX           |
| **5. Script Scraping, ETL & Verifikasi** | [`src/`](src/)                                                                           | Kode Python modular (`01_scrape_data.py` s.d. `05_build_ppt.py`)                     |
| **6. File Presentasi (PPTX)**            | [`output/Presentasi_UAS_Data_Warehouse.pptx`](output/Presentasi_UAS_Data_Warehouse.pptx) | 10 slide paparan eksekutif & visualisasi analisis                                    |
| **7. Video Presentasi YouTube**          | `https://youtu.be/CbI4Hi3kAQU`                                                           | Presentasi + demo live dashboard Excel BI _(Public / Unlisted)_                      |

---

## 📊 Ringkasan Metrik Utama (_Executive Snapshot_)

|   Total Review Bersih    | Roaster Aktif Unik | Rata-rata Rating | Rata-rata Harga / 100g |  Pangsa Single-Origin  | Skor Exceptional (95+) |
| :----------------------: | :----------------: | :--------------: | :--------------------: | :--------------------: | :--------------------: |
| **499** _(dari 500 raw)_ |      **148**       | **94.08** / 100  |    **`$15.17` USD**    | **74.1%** _(370 kopi)_ | **40.7%** _(203 kopi)_ |

---

## 🏗️ Arsitektur ETL & Kimball Star Schema

### Alur Pipeline End-to-End

```mermaid
flowchart LR
    A["1. Extract (HTML Scraping)<br/>CoffeeReview.com (25 halaman)<br/>500 Raw Records"] --> B["2. Transform (Cleaning & ETL)<br/>Dedup, Konversi 7 Mata Uang,<br/>Normalisasi oz/g -> USD/100g"]
    B --> C["3. Load (Star Schema)<br/>1 Fact + 4 Dimensions<br/>CSV & SQLite (499 Clean)"]
    C --> D["4. Excel Modern BI<br/>KPI Dinamis, 6 Grafik,<br/>Tabel OLAP, Power Pivot & DAX"]
    D --> E["5. Reporting<br/>10-Slide PPTX &<br/>Video Presentasi YouTube"]
```

### Model Dimensional (_Kimball Star Schema_)

> [!NOTE]
> **Deklarasi Grain Eksplisit:** 1 baris pada `fact_coffee_review` merepresentasikan **1 ulasan kopi spesialti unik (`review_slug_nk`)** yang dirilis oleh **1 roaster** pada **1 bulan publikasi (`date_key`)**.

```mermaid
erDiagram
    FACT_COFFEE_REVIEW {
        int review_fact_id PK
        string review_slug_nk "Degenerate Dim"
        int date_key FK
        int roaster_key FK
        int origin_key FK
        int coffee_profile_key FK
        int review_count "Additive (1)"
        int has_price_flag "Additive (0/1)"
        int descriptor_word_count "Additive"
        int rating_score "Non-Additive (AVG)"
        decimal pack_price_usd "Non-Additive"
        decimal pack_weight_grams "Non-Additive"
        decimal price_per_100g_usd "Non-Additive (AVG)"
    }
    DIM_DATE {
        int date_key PK
        string year_month
        int year
        string quarter
        int month_num
        string month_name
        string season_label
    }
    DIM_ROASTER {
        int roaster_key PK
        string roaster_nk
        string roaster_name
        string roaster_activity_tier
    }
    DIM_ORIGIN {
        int origin_key PK
        string origin_nk
        string origin_country
        string origin_region
        int is_single_origin_flag
    }
    DIM_COFFEE_PROFILE {
        int coffee_profile_key PK
        string brew_category
        string flavor_family
        string rating_tier
        string price_tier
        int price_tier_order
    }
    FACT_COFFEE_REVIEW }o--|| DIM_DATE : "date_key"
    FACT_COFFEE_REVIEW }o--|| DIM_ROASTER : "roaster_key"
    FACT_COFFEE_REVIEW }o--|| DIM_ORIGIN : "origin_key"
    FACT_COFFEE_REVIEW }o--|| DIM_COFFEE_PROFILE : "coffee_profile_key"
```

<details>
<summary><b>Klik untuk melihat Strategi Dimensi & Klasifikasi Measures</b></summary>

- **`dim_date` (11 baris | Type 0 Static):** Mencakup 11 bulan aktif (`2026-02` hingga `2026-12`).
- **`dim_roaster` (148 baris | SCD Type 1):** Mengelompokkan keaktifan roaster ke `High-Volume (10+)`, `Active (5-9)`, `Moderate (2-4)`, dan `Single Review (1)`.
- **`dim_origin` (24 baris | SCD Type 1):** Hierarki `origin_region` → `origin_country` dan indikator `is_single_origin_flag`.
- **`dim_coffee_profile` (84 baris | Junk Dimension):** Menggabungkan atribut kardinalitas rendah (`brew_category`, `flavor_family`, `rating_tier`, `price_tier`) beserta `price_tier_order` (`0–4`) untuk pengurutan logis di dashboard.
- **Klasifikasi Measures:** `review_count`, `has_price_flag`, dan `descriptor_word_count` bersifat **Additive** (valid di-`SUM`), sedangkan `rating_score` dan `price_per_100g_usd` bersifat **Non-Additive** (wajib diagregasi memakai `AVG`/`MIN`/`MAX`).

</details>

---

## 🧹 Audit Kualitas Data (_Before vs After Cleaning_)

Data hasil scraping mentah mengandung inkonsistensi nyata yang diselesaikan di [`src/02_clean_and_etl.py`](src/02_clean_and_etl.py) (laporan lengkap: [`cleaning_report.md`](data/processed/cleaning_report.md)):

| Aspek Kualitas Data                  | Sebelum Cleaning (Raw) | Sesudah Cleaning (Warehouse) | Tindakan ETL                                                                             |
| :----------------------------------- | :--------------------: | :--------------------------: | :--------------------------------------------------------------------------------------- |
| **Total Baris Ulasan Kopi**          |         `500`          |            `499`             | Deduplikasi `review_slug_nk` & `(roaster + coffee_name)`                                 |
| **Baris Duplikat (Quarantine)**      |          `—`           |             `1`              | Dikarantina ke [`rejected_rows.csv`](data/processed/rejected_rows.csv) beserta alasannya |
| **Harga Non-USD (7 Mata Uang)**      |         `137`          |             `0`              | Konversi FX terstandarisasi (`NT$`, `Kč`, `£`, `SGD`, `AU$`, `HK$`) → USD                |
| **Satuan Berat Campuran**            |   `364 oz` / `134 g`   |      `496` (`USD/100g`)      | Konversi `oz`/`g` ke gram, hitung `price_per_100g_usd` & perbaiki typo `` `$70/00` ``    |
| **Format Kapsul / Pod**              |          `3`           |  Flag `has_price_flag = 0`   | Dipisah ke `brew_category = 'Capsule / Pod'` agar rata-rata/100g tidak bias              |
| **Ekstraksi Negara Asal (_Origin_)** |  Teks tak terstruktur  |  `24` origin & `7` kawasan   | Regex _parsing_ nama negara & region dari judul dan catatan ulasan                       |

---

## 📈 Rumusan Masalah, Operasi OLAP & Temuan Utama

|  No   | Rumusan Masalah Bisnis                                                         | Operasi OLAP                                             | Temuan Kuantitatif Utama                                                                                                                                                                                                                              | Implikasi Bisnis Digital                                                                                                                          |
| :---: | :----------------------------------------------------------------------------- | :------------------------------------------------------- | :---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | :------------------------------------------------------------------------------------------------------------------------------------------------ |
| **1** | Origin & kawasan mana yang mendominasi pasar serta meraih skor tertinggi?      | **Roll-up & Drill-down**<br>(`region` → `country`)       | **Colombia** terbanyak (`104` / `20.8%`, skor `94.22`), disusul **Ethiopia** (`75` / `15.0%`, skor `94.20`). **Panama** meraih skor tertinggi (`95.54`), sementara **Indonesia** meraih skor `93.50` di harga sangat kompetitif (`` `$7.55/100g` ``). | Roastery & e-commerce kopi Indonesia memiliki daya saing _value-for-money_ tinggi untuk diekspos di segmen global.                                |
| **2** | Bagaimana tren rilis kopi, skor kualitas, dan harga antar bulan di tahun 2026? | **Roll-up & Slice**<br>(`year` → `quarter` → `month`)    | Aktivitas rilis memuncak pada **September 2026** (`97` ulasan), **Agustus** (`78`), dan **November** (`74`). Skor kualitas stabil (`93.56–94.47`), harga rata-rata berkisar `` `$8.51–$20.44/100g` ``.                                                | Peluncuran seri _micro-lot_ dan kampanye pemasaran digital kopi spesialti optimal difokuskan pada periode Q3–Q4.                                  |
| **3** | Apakah skor rating lebih tinggi berbanding lurus dengan harga `USD/100g`?      | **Dice**<br>(`rating_tier` × `price_tier`)               | **Ya, korelasi positif kuat.** Tier _Exceptional (95+)_ (`203` kopi) rata-rata berharga `` `$21.83/100g` `` — hampir **2x lipat** dibanding _Outstanding (93-94)_ (`` `$10.94/100g` ``).                                                              | Peningkatan skor _cupping_ menembus angka `95+` memberikan _pricing power_ premium hingga dua kali lipat.                                         |
| **4** | Roaster mana yang paling aktif & bagaimana _positioning_ harganya?             | **Drill-down & Dice**<br>(`tier` → `roaster` × `price`)  | Dari `148` roaster, `10` masuk tier _High-Volume (10+)_. **JBC Coffee Roasters** memimpin volume (`48` review, skor `94.75`, `` `$10.08/100g` ``), sedangkan **Paradise Roasters** (`27`, `95.07`, `` `$60.15/100g` ``) fokus segmen ultra-premium.   | Pelaku bisnis kopi dapat memilih _positioning_ jelas: _Value Quality Leader_ (~`` `$10/100g` ``) atau _Ultra-Reserve Luxury_ (`` `$60+/100g` ``). |
| **5** | Profil rasa & metode seduh apa yang paling mendominasi pasar premium?          | **Slice & Pivot**<br>(`flavor_family` × `brew_category`) | **Fruity & Berry** menguasai `56.9%` pasar (`284` review), sedangkan **Floral & Tea-Like** (`18.8%`) meraih skor tertinggi (`94.66`, `` `$22.88/100g` ``). **Filter / Pour-Over** mendominasi `87.2%` pasar.                                          | Katalog e-commerce kopi sebaiknya menyediakan filter _Flavor Family_ (_Fruity_, _Floral_, _Chocolate_) untuk memandu pembeli baru.                |

---

## 📁 Struktur Direktori Repositori

<details>
<summary><b>Klik untuk melihat susunan lengkap folder & fungsi setiap file</b></summary>

```text
Project UAS Data Warehouse/
├── data/
│   ├── raw/
│   │   └── dataset_raw.csv                  # 500 baris mentah hasil HTML scraping
│   ├── processed/
│   │   ├── dataset_cleaned.csv              # 499 baris bersih siap analisis
│   │   ├── rejected_rows.csv                # 1 baris duplikat (audit quarantine)
│   │   ├── cleaning_report.json             # Metrik profil & cleaning (JSON)
│   │   └── cleaning_report.md               # Laporan audit Before vs After
│   └── warehouse/
│       ├── dim_date.csv                     # Dimensi waktu (11 bulan)
│       ├── dim_roaster.csv                  # Dimensi roaster (148 roaster)
│       ├── dim_origin.csv                   # Dimensi origin (24 negara/kategori)
│       ├── dim_coffee_profile.csv           # Junk dimension (84 profil)
│       ├── fact_coffee_review.csv           # Tabel fakta (499 transaksi review)
│       └── dw_specialty_coffee.sqlite       # Database SQLite Star Schema
├── sql/
│   └── schema.sql                           # DDL SQLite + PK/FK/CHECK/Indexes
├── src/
│   ├── 01_scrape_data.py                    # HTML scraper CoffeeReview.com
│   ├── 02_clean_and_etl.py                  # Cleaning, FX/weight ETL & loader SQLite
│   ├── 03_verify_warehouse.py               # Suite verifikasi integritas DW
│   ├── 04_build_excel_bi.py                 # Generator workbook Excel BI & grafik
│   └── 05_build_ppt.py                      # Generator grafik matplotlib & 10 slide PPTX
├── output/
│   ├── Analisis_Data_Warehouse_BI.xlsx      # Deliverable Excel hasil analisis Power BI
│   └── Presentasi_UAS_Data_Warehouse.pptx   # Deliverable presentasi PowerPoint
├── docs/
│   ├── Panduan_PowerPivot_DAX_Excel.md      # Langkah mengaktifkan Power Pivot & Slicers
│   ├── Naskah_Video_Presentasi_YouTube.md   # Skrip narasi & storyboard demo video
│   └── Panduan_Pengerjaan_dan_Pemahaman_Proyek.md # Dokumentasi belajar end-to-end
├── .gitignore
├── requirements.txt
└── README.md
```

</details>

---

## ⚙️ Cara Menjalankan Ulang Pipeline

Pastikan Python 3.11+ sudah terpasang, lalu jalankan perintah berikut dari root direktori proyek:

```powershell
# 1. Instal dependensi
pip install -r requirements.txt

# 2. Ekstrak data mentah (HTML Web Scraping 25 halaman)
python src/01_scrape_data.py

# 3. Jalankan data cleaning, transformasi & pemuatan Star Schema SQLite
python src/02_clean_and_etl.py

# 4. Verifikasi integritas referensial, rekonsiliasi & SQLite PRAGMA
python src/03_verify_warehouse.py

# 5. Bangun ulang workbook Excel BI & presentasi PowerPoint
python src/04_build_excel_bi.py
python src/05_build_ppt.py
```

<details>
<summary><b>Formula DAX Measures (Excel Power Pivot / Power BI) & Hasil Verifikasi DW</b></summary>

```dax
Total Reviews           := SUM(tbl_fact_coffee_review[review_count])
Active Roasters         := DISTINCTCOUNT(tbl_fact_coffee_review[roaster_key])
Avg Rating Score        := AVERAGE(tbl_fact_coffee_review[rating_score])
Avg Price per 100g (USD):= AVERAGE(tbl_fact_coffee_review[price_per_100g_usd])
Single Origin Share     := DIVIDE(CALCULATE([Total Reviews], tbl_dim_origin[is_single_origin_flag] = 1), [Total Reviews], 0)
Exceptional 95+ Rate    := DIVIDE(CALCULATE([Total Reviews], tbl_dim_coffee_profile[rating_tier] = "Exceptional (95+)"), [Total Reviews], 0)
```

Output pemeriksaan otomatis `python src/03_verify_warehouse.py`:

```text
ALL COFFEE WAREHOUSE VERIFICATION CHECKS PASSED!
- Clean & Fact rows     : 499
- Distinct months       : 11
- Roasters / Origins    : 148 / 24
- Coffee Profiles       : 84
- Avg Rating Score      : 94.08
- Price/100g Sum (USD)  : 7,526.33
```

Untuk mengaktifkan **Power Pivot Data Model & Slicers interaktif** di Microsoft Excel, lihat [`docs/Panduan_PowerPivot_DAX_Excel.md`](docs/Panduan_PowerPivot_DAX_Excel.md).

</details>
