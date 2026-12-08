# Laporan Audit Data Cleaning & ETL Pipeline (Specialty Coffee)

## 1. Ringkasan Before vs After

| Metrik Kualitas Data | Sebelum Cleaning (Raw) | Sesudah Cleaning (Warehouse) |
| :--- | ---: | ---: |
| Total Baris Ulasan Kopi | 500 | 499 |
| Baris Duplikat / Ditolak (Quarantine) | - | 1 |
| Harga Mata Uang Non-USD (NT$, Kč, £, SGD, AU$, HK$) | 137 | 0 (dikonversi ke USD) |
| Satuan Berat Campuran (oz vs gram -> standar 100g) | 364 oz / 134 g | 496 terstandarisasi USD/100g |
| Format Kapsul / Pod (non-gram berat) | 3 | Ditandai `has_price_flag = 0` & `Capsule / Pod` |
| Ekstraksi Negara Asal (*Origin*) | Tidak terstruktur di judul | 24 origin terklasifikasi |

## 2. Rincian Baris Ditolak (`rejected_rows.csv`)

- **Duplicate (roaster_name + coffee_name) - kept latest**: 1 baris

## 3. Ringkasan Tabel Star Schema (`data/warehouse/`)

| Tabel | Jenis | Jumlah Baris |
| :--- | :--- | ---: |
| `fact_coffee_review` | Fact Table | 499 |
| `dim_date` | Dimension | 11 |
| `dim_roaster` | Dimension | 148 |
| `dim_origin` | Dimension | 24 |
| `dim_coffee_profile` | Junk Dimension | 84 |