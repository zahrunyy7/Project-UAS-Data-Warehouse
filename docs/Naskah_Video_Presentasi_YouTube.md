# Naskah & Storyboard Video Presentasi YouTube — Specialty Coffee (7–8 Menit)

> **Catatan Teknis Sebelum Merekam:**
> - Rekam layar pada resolusi **1080p** (OBS Studio / PowerPoint Screen Recording / Clipchamp).
> - Siapkan 3 jendela terbuka: **Slide PowerPoint (`Presentasi_UAS_Data_Warehouse.pptx`)**, **Excel BI (`Analisis_Data_Warehouse_BI.xlsx`)**, dan **VS Code / GitHub Repository**.
> - Saat mengunggah ke YouTube, pilih visibilitas **Public** atau **Unlisted** (JANGAN *Private*).

---

## Segmen 1 — Pembukaan & Latar Belakang (Slide 1–2 | ~1 Menit)
**Tampilan Layar:** Slide 1 (Cover) $\rightarrow$ Slide 2 (Scraping).

> *"Assalamualaikum warahmatullahi wabarakatuh, selamat pagi/siang Ibu Eka Yuniar, S.Kom., MMSI selaku dosen pengampu mata kuliah Data Warehouse, serta teman-teman Prodi Bisnis Digital. Perkenalkan saya [Nama Anda], NIM [NIM Anda]. Pada presentasi UAS ini saya membawakan proyek berjudul **Perancangan Data Warehouse & Analisis Business Intelligence Pasar, Kualitas & Harga Specialty Coffee Global**.*
>
> *Untuk menjawab kebutuhan analisis bisnis industri kopi—seperti asal biji terbaik, strategi harga per gram, dan profil rasa yang paling diminati—saya mengumpulkan data secara langsung menggunakan metode **HTML web scraping** pada situs **CoffeeReview.com** sebanyak 25 halaman menggunakan Python (`requests` dan `BeautifulSoup4`). Total terkumpul **500 baris ulasan kopi mentah**, jauh melampaui syarat minimum 250 data."*

---

## Segmen 2 — Rumusan Masalah & Pipeline Data Cleaning (Slide 3–4 | ~1.5 Menit)
**Tampilan Layar:** Slide 3 $\rightarrow$ Slide 4 $\rightarrow$ Tunjukkan sekilas `02_clean_and_etl.py` dan `cleaning_report.md`.

> *"Saya merumuskan lima pertanyaan bisnis utama yang dipetakan ke operasi OLAP: mulai dari dominasi negara asal kopi (*Roll-up & Drill-down*), tren bulanan sepanjang 2026, korelasi antara skor kualitas dan harga terstandarisasi, positioning roaster aktif, hingga dominasi profil rasa dan metode seduh.*
>
> *Data mentah hasil scraping memiliki banyak tantangan nyata: terdapat 137 harga non-USD dalam 6 mata uang asing seperti `NT$`, `Kč`, `£`, `SGD`, `AU$`, dan `HK$`, satuan berat campuran antara `ounces` dan `grams`, 3 produk berbentuk kapsul/pod, hingga typo penulisan harga `$70/00/4 ounces`. Melalui pipeline ETL di `02_clean_and_etl.py`, seluruh harga berhasil dikonversi ke mata uang USD dan dinormalisasi menjadi metrik yang adil yaitu **harga per 100 gram (`price_per_100g_usd`)**. Satu baris duplikat dikarantina ke `rejected_rows.csv`, menyisakan **499 data bersih unik**."*

---

## Segmen 3 — Desain Star Schema & Verifikasi Warehouse (Slide 5 | ~1 Menit)
**Tampilan Layar:** Slide 5 $\rightarrow$ Tunjukkan file `sql/schema.sql` dan hasil sukses `03_verify_warehouse.py`.

> *"Data bersih tersebut dimodelkan ke dalam **Kimball Star Schema** dan dimuat ke database SQLite `dw_specialty_coffee.sqlite`. Grain tabel fakta `fact_coffee_review` ditetapkan secara tegas: 1 baris merepresentasikan 1 ulasan kopi spesialti unik oleh 1 roaster pada 1 bulan publikasi. Tabel fakta terhubung ke empat dimensi: `dim_date` (11 bulan di 2026), `dim_roaster` (148 roaster), `dim_origin` (24 origin), dan `dim_coffee_profile` (84 profil kombinasi brew, rasa, rating, dan price tier).*
>
> *Skrip `03_verify_warehouse.py` memverifikasi 0 orphan foreign keys, rekonsiliasi angka 100% cocok, serta `PRAGMA foreign_key_check` SQLite lulus tanpa error."*

---

## Segmen 4 — Demo Live Excel BI & Pembahasan Temuan (Slide 6–8 + Live Excel | ~3 Menit)
**Tampilan Layar:** Beralih ke **Microsoft Excel (`output/Analisis_Data_Warehouse_BI.xlsx`)** -> Tunjukkan `01_Dashboard_BI`, KPI Cards, 6 grafik, dan tabel OLAP (atau Slicer Power Pivot), lalu kembali ke Slide 6–8.

> *"Mari kita lihat dashboard pada `output/Analisis_Data_Warehouse_BI.xlsx`. Di bagian atas terdapat 6 KPI dinamis: **499 ulasan kopi**, **148 roaster aktif**, **rata-rata skor 94.08**, **rata-rata harga $15.17 per 100g**, **74.1% kopi berjenis single-origin**, dan **40.7% meraih skor Exceptional 95 ke atas**.*
>
> *Pertama, dari sisi origin, **Colombia** memimpin volume dengan 104 ulasan (20.8%, skor rata-rata 94.22), disusul **Ethiopia** (75 ulasan, 15.0%) dan **Kenya** (34 ulasan). Menariknya, **Panama** meraih skor rata-rata tertinggi sebesar 95.54, sementara **Indonesia** mencatat skor sangat baik di angka 93.50 dengan harga rata-rata hanya **$7.55 per 100g**—menunjukkan daya saing value kopi Nusantara.*
>
> *Kedua, pada tren bulanan sepanjang Februari hingga Desember 2026, aktivitas rilis kopi memuncak pada **September 2026 sebanyak 97 ulasan**, diikuti Agustus (78) dan November (74).*
>
> *Ketiga, terdapat korelasi positif yang sangat kuat antara kualitas dan harga: kopi dengan rating **Exceptional (95+)** rata-rata dijual **$21.83 per 100g**—hampir dua kali lipat lebih mahal dibanding tier **Outstanding (93–94)** sebesar **$10.94 per 100g**.*
>
> *Keempat dan kelima, dari 148 roaster, **JBC Coffee Roasters** paling produktif dengan 48 ulasan (rata-rata skor 94.75 pada harga ekonomis $10.08/100g), kontras dengan **Paradise Roasters** yang bermain di segmen ultra-premium ($60.15/100g). Dari sisi profil rasa, karakter **Fruity & Berry** menguasai 56.9% pasar, sedangkan karakter **Floral & Tea-Like** meraih skor tertinggi rata-rata 94.66 dengan metode seduh **Filter/Pour-Over** sebesar 87.2%."*

---

## Segmen 5 — Kesimpulan, Rekomendasi & Penutup (Slide 9–10 | ~1 Menit)
**Tampilan Layar:** Slide 9 $\rightarrow$ Slide 10 $\rightarrow$ Tunjukkan halaman GitHub Repository di browser.

> *"Sebagai kesimpulan, perancangan Data Warehouse Star Schema berhasil mengubah ratusan ulasan mentah lintas mata uang dan satuan berat menjadi analitik bisnis yang presisi. Pelaku e-commerce dan roastery Indonesia memiliki peluang besar menonjolkan kopi single-origin bernilai tinggi dengan pengelompokan katalog berbasis profil rasa dan transparansi harga per 100 gram.*
>
> *Seluruh source code, dataset, database SQLite, file Excel BI, dan slide PPT telah tersedia pada repositori GitHub Public yang tertera di deskripsi video. Terima kasih atas perhatian Ibu Eka dan teman-teman. Wassalamualaikum warahmatullahi wabarakatuh."*
