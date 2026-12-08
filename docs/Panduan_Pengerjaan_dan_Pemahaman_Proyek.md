# Panduan Pengerjaan Mandiri & Pemahaman Mendalam: Project UAS Data Warehouse (Specialty Coffee)

Dokumen ini adalah **panduan belajar sekaligus tutorial langkah demi langkah dari nol sampai akhir** agar Anda dapat mengerjakan ulang proyek ini secara mandiri dan memahami secara mendalam konsep **Data Warehouse**, **ETL**, **Kimball Star Schema**, **OLAP**, dan **Excel Modern BI** pada studi kasus **Pasar, Kualitas & Harga Specialty Coffee Global**.

- **Mata Kuliah:** Data Warehouse (Prodi Bisnis Digital — Semester 4)
- **Dosen Pengampu:** Eka Yuniar, S.Kom., MMSI
- **Batas Pengumpulan:** Selasa, 8 Desember 2026

---

## Bagian 1: Memahami Konsep Inti Data Warehouse pada Proyek Kopi

```mermaid
flowchart LR
    S["1. Extract (HTML Scraping)<br/>CoffeeReview.com 25 hal.<br/>(500 raw reviews)"] --> T["2. Transform (Cleaning & ETL)<br/>Dedup, FX -> USD, oz/g -> 100g<br/>(499 clean + 1 rejected)"]
    T --> L["3. Load (Kimball Star Schema)<br/>1 Fact + 4 Dimensi<br/>(CSV & SQLite)"]
    L --> BI["4. OLAP & Excel BI<br/>KPI, Tabel OLAP, Chart,<br/>Power Pivot & DAX"]
    BI --> D["5. Deliverables<br/>GitHub + PPTX + Video YT"]
```

### Mengapa Proyek Ini Menggunakan Kimball Star Schema?
Data mentah hasil scraping web hanyalah tabel datar yang penuh inkonsistensi (mata uang berbeda, satuan berat berbeda, teks origin belum terpisah). Dalam **Data Warehouse**, data tersebut diproses lewat pipeline **ETL (Extract, Transform, Load)** menjadi:

1. **Tabel Fakta (`fact_coffee_review`) & Deklarasi *Grain*:**
   > **Grain Eksplisit:** 1 baris pada `fact_coffee_review` merepresentasikan **1 ulasan kopi spesialti unik (`review_slug_nk`)** oleh **1 roaster** pada **1 bulan publikasi (`date_key`)**.
2. **Perbedaan *Additive* vs *Non-Additive Measures*:**
   - **Additive Measures (Valid di-`SUM`):** `review_count` (`1`), `has_price_flag` (`0`/`1`), `descriptor_word_count`.
   - **Non-Additive Measures (Gunakan `AVG`/`MIN`/`MAX`, JANGAN di-`SUM`):** `rating_score`, `pack_price_usd`, `pack_weight_grams`, `price_per_100g_usd`. Menjumlahkan skor rating atau harga antar kopi tidak masuk akal secara bisnis; yang dianalisis adalah rata-ratanya.
3. **Strategi Dimensi (*SCD* & *Junk Dimension*):**
   - `dim_date` (**Type 0 — Static**): Bulan & kuartal publikasi (`2026-02` s.d. `2026-12`).
   - `dim_roaster` & `dim_origin` (**SCD Type 1**): Atribut roaster (`roaster_activity_tier`) dan negara/kawasan asal biji (`origin_country`, `origin_region`).
   - `dim_coffee_profile` (**Junk Dimension**): Menggabungkan 4 atribut deskriptif berkardinalitas rendah (`brew_category`, `flavor_family`, `rating_tier`, `price_tier`) menjadi 1 tabel dimensi (`84` kombinasi unik) agar tabel fakta tetap ramping.
   - `review_slug_nk` (**Degenerate Dimension**): Kunci alami ulasan yang disimpan langsung di tabel fakta.

---

## Bagian 2: Langkah-demi-Langkah Mengerjakan dari Awal sampai Akhir

### Tahap 0 — Persiapan Lingkungan & Struktur Proyek
1. Pastikan **Python 3.11+**, **Git**, **Microsoft Excel**, dan **Microsoft PowerPoint** terpasang.
2. Buka PowerShell di `d:\Project UAS Data Warehouse\` dan instal paket:
   ```powershell
   pip install -r requirements.txt
   ```

### Tahap 1 — Merancang Skema Database (`sql/schema.sql`)
Buka [schema.sql](../sql/schema.sql):
- `PRAGMA foreign_keys = ON;` memastikan integritas referensial aktif di SQLite.
- Tabel dimensi (`dim_date`, `dim_roaster`, `dim_origin`, `dim_coffee_profile`) dibuat lebih dulu dengan *Surrogate Key* (`INTEGER PRIMARY KEY AUTOINCREMENT`), diikuti `fact_coffee_review` beserta `CHECK` constraints dan 5 indeks (`CREATE INDEX`).

### Tahap 2 — Extract: HTML Web Scraping (`src/01_scrape_data.py`)
Buka [01_scrape_data.py](../src/01_scrape_data.py):
- `fetch_html_with_retry()` mengambil HTML halaman 1 s.d. 25 dari `https://www.coffeereview.com/review/` dengan jeda sopan `0.45` detik.
- `parse_review_cards()` mem-parsing elemen `div.review-template` memakai `BeautifulSoup4` (`span.review-template-rating`, `p.review-roaster`, `h2.review-title`, `div.row-1 div.col-3`, dan `div.row-2 p`).
- Jalankan:
  ```powershell
  python src/01_scrape_data.py
  ```
- Hasil: `500` baris mentah tersimpan utuh di `data/raw/dataset_raw.csv` (jangan diedit manual!).

### Tahap 3 — Transform & Load: Data Cleaning & ETL (`src/02_clean_and_etl.py`)
Buka [02_clean_and_etl.py](../src/02_clean_and_etl.py) dan pahami **6 transformasi nyata** yang terjadi:

1. **Deduplikasi & Karantina (`rejected_rows.csv`):**
   - Menghapus duplikat `review_slug_nk` dan kombinasi `(roaster_name + coffee_name)` dengan menyimpan yang terbaru (`1` baris duplikat *Wilton Benitez Pink Bourbon* dikarantina ke `rejected_rows.csv`, tersisa **`499` baris bersih**).
2. **Konversi 7 Mata Uang ke USD (`detect_currency_and_amount()` & `FX_TO_USD`):**
   - Mengonversi `137` harga non-USD (`NT $`, `Kč`, `£`, `SGD $`, `AU$`, `HK $`) ke kurs USD, sekaligus memperbaiki typo sumber `$70/00/4 ounces` menjadi `$70.00/4 ounces`.
3. **Standarisasi Satuan Berat ke `USD per 100g` (`parse_weight_grams()` & `normalize_price_to_usd_100g()`):**
   - Mengonversi `364` kemasan `ounces` (`* 28.3495` g) dan `134` kemasan `grams` menjadi gram, lalu menghitung `price_per_100g_usd = (pack_price_usd / pack_weight_grams) * 100`. Ini kunci analitis agar kemasan `4 oz` dan `12 oz` bisa dibandingkan secara adil.
4. **Penanganan Format Kapsul/Pod (`classify_brew_category()`):**
   - `3` ulasan kapsul/pod (`£35/10 capsules`, `£25/25 pods`) ditandai `brew_category = "Capsule / Pod"` dan `has_price_flag = 0` agar tidak mengacaukan rata-rata harga per 100 gram.
5. **Ekstraksi Negara Asal & Profil Rasa (`classify_origin()` & `classify_flavor_family()`):**
   - Mengklasifikasikan `24` origin (seperti *Colombia*, *Ethiopia*, *Kenya*, *Panama*, *Hawaii*, *Taiwan*, *Indonesia*) dan `6` keluarga rasa (*Fruity & Berry*, *Floral & Tea-Like*, *Chocolate & Nutty*, *Citrus & Bright*, *Spiced & Earthy*, *Sweet & Caramel*).
6. **Pemuatan Star Schema & SQLite:**
   - Jalankan:
     ```powershell
     python src/02_clean_and_etl.py
     ```
   - Periksa hasil audit di [cleaning_report.md](../data/processed/cleaning_report.md).

### Tahap 4 — Verifikasi Integritas Warehouse (`src/03_verify_warehouse.py`)
Jalankan suite pengujian otomatis:
```powershell
python src/03_verify_warehouse.py
```
Memastikan `499 >= 250` data bersih, `0` duplikat, `0` *orphan foreign keys*, rekonsiliasi total harga/100g (`$7,526.33`) dan total skor identik, `11` bulan aktif di `dim_date`, serta `PRAGMA foreign_key_check` & `integrity_check` SQLite = OK.

**Latihan Query SQL OLAP Mandiri:**
```powershell
python -c "import sqlite3, pandas as pd; c = sqlite3.connect('data/warehouse/dw_specialty_coffee.sqlite'); print(pd.read_sql_query('SELECT o.origin_country, COUNT(*) AS reviews, ROUND(AVG(f.rating_score), 2) AS avg_rating, ROUND(AVG(f.price_per_100g_usd), 2) AS avg_usd_100g FROM fact_coffee_review f JOIN dim_origin o ON f.origin_key = o.origin_key GROUP BY o.origin_country ORDER BY reviews DESC LIMIT 10', c))"
```

### Tahap 5 — Membangun Excel BI (`src/04_build_excel_bi.py`)
Jalankan:
```powershell
python src/04_build_excel_bi.py
```
Workbook [Analisis_Data_Warehouse_BI.xlsx](../output/Analisis_Data_Warehouse_BI.xlsx) berisi 11 sheet termasuk `01_Dashboard_BI` dengan 6 KPI formula dinamis, 6 grafik native Excel, dan 6 blok tabel OLAP. Untuk mengaktifkan **Power Pivot Data Model & Slicers**, ikuti [Panduan_PowerPivot_DAX_Excel.md](./Panduan_PowerPivot_DAX_Excel.md).

### Tahap 6 — Membangun Presentasi PPTX (`src/05_build_ppt.py`)
Jalankan:
```powershell
python src/05_build_ppt.py
```
Menghasilkan 6 grafik `matplotlib` beresolusi tinggi dan 10 slide [Presentasi_UAS_Data_Warehouse.pptx](../output/Presentasi_UAS_Data_Warehouse.pptx). Jangan lupa isi `[Nama Lengkap Mahasiswa / NIM]` pada Slide 1 serta link GitHub & YouTube pada Slide 10.

### Tahap 7 — Upload ke GitHub (Public) & Rekam Video YouTube
1. Push ke GitHub (Public):
   ```powershell
   git init
   git add .
   git commit -m "Project UAS Data Warehouse: Specialty Coffee Scraping, ETL, Star Schema & BI"
   git branch -M main
   git remote add origin https://github.com/<username-anda>/<nama-repo>.git
   git push -u origin main
   ```
2. Rekam video presentasi (7–8 menit) mengikuti [Naskah_Video_Presentasi_YouTube.md](./Naskah_Video_Presentasi_YouTube.md), unggah ke YouTube sebagai **Public** atau **Unlisted**, lalu kumpulkan seluruh deliverables sebelum **Selasa, 8 Desember 2026**.

---

## Bagian 3: Bank Tanya-Jawab untuk Presentasi / Uji Pemahaman

1. **Mengapa harga per kemasan (`$12` vs `$29.90`) tidak langsung dibandingkan tanpa ETL?**
   > Karena berat kemasan berbeda-beda (`4 oz`, `8 oz`, `12 oz`, `200 g`, `250 g`) dan mata uangnya ada 7 jenis (`USD`, `NT$`, `Kč`, `£`, `SGD`, `AU$`, `HK$`). ETL mengonversi semuanya menjadi **`price_per_100g_usd`** sehingga komparasi harga antar kopi menjadi adil dan akurat.
2. **Mengapa `3` produk kapsul/pod diberi `has_price_flag = 0`?**
   > Karena satuannya adalah `10 capsules` dan `25 pods` (jumlah kapsul, bukan berat biji dalam gram). Jika dipaksa masuk ke rata-rata harga per 100g, datanya menjadi tidak valid secara statistik.
3. **Apa temuan bisnis utama bagi industri kopi Indonesia dari hasil analisis ini?**
   > Kopi asal *Indonesia* meraih rata-rata rating tinggi (**93.50**) dengan harga rata-rata hanya **$7.55/100g**—jauh lebih terjangkau dibanding *Colombia* (`$12.31/100g`, skor `94.22`) maupun *Panama* (`$66.54/100g`, skor `95.54`). Ini membuktikan kopi Indonesia memiliki daya saing *value-for-money* yang sangat kuat di pasar global.
