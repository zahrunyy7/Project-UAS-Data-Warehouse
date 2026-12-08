# Panduan Finalisasi Power Pivot Data Model, DAX Measures & Slicer di Microsoft Excel

File `output/Analisis_Data_Warehouse_BI.xlsx` telah berisi seluruh tabel Star Schema Kopi Spesialti, KPI dinamis, Tabel OLAP, serta 6 grafik native Excel. Untuk mengaktifkan **Excel Power Pivot Data Model & Interactive Slicers** langsung di `EXCEL.EXE`:

---

## Langkah 1 — Aktifkan Power Pivot Add-in (Sekali Saja)
1. Buka `EXCEL.EXE` dan buka `output/Analisis_Data_Warehouse_BI.xlsx`.
2. Klik **File -> Options -> Add-ins**.
3. Pada dropdown **Manage**, pilih **COM Add-ins**, klik **Go...**.
4. Centang **Microsoft Power Pivot for Excel**, lalu klik **OK**. Tab **Power Pivot** akan muncul di Ribbon.

---

## Langkah 2 — Masukkan Tabel Star Schema ke Data Model
1. Buka sheet `04_Fact_Coffee_Review`, klik salah satu sel di dalam tabel, lalu klik **Power Pivot -> Add to Data Model**.
2. Ulangi langkah yang sama untuk keempat tabel dimensi:
   - `05_Dim_Date` (`tbl_dim_date`)
   - `05_Dim_Roaster` (`tbl_dim_roaster`)
   - `05_Dim_Origin` (`tbl_dim_origin`)
   - `05_Dim_Coffee_Profile` (`tbl_dim_coffee_profile`)

---

## Langkah 3 — Hubungkan Relasi Star Schema (Diagram View)
1. Di jendela **Power Pivot**, klik **Home -> View -> Diagram View**.
2. Tarik relasi (*drag & drop*) dari kolom Primary Key dimensi ke Foreign Key di `tbl_fact_coffee_review` (relasi **1-to-Many**):
   - `tbl_dim_date[date_key]` $\rightarrow$ `tbl_fact_coffee_review[date_key]`
   - `tbl_dim_roaster[roaster_key]` $\rightarrow$ `tbl_fact_coffee_review[roaster_key]`
   - `tbl_dim_origin[origin_key]` $\rightarrow$ `tbl_fact_coffee_review[origin_key]`
   - `tbl_dim_coffee_profile[coffee_profile_key]` $\rightarrow$ `tbl_fact_coffee_review[coffee_profile_key]`

---

## Langkah 4 — Input 6 DAX Measures Utama
Di jendela **Power Pivot**, beralih ke **Data View** -> pilih tab `tbl_fact_coffee_review` -> klik pada area *Calculation Area* di bawah tabel dan ketikkan formula berikut:

```dax
Total Reviews := SUM(tbl_fact_coffee_review[review_count])
```

```dax
Active Roasters := DISTINCTCOUNT(tbl_fact_coffee_review[roaster_key])
```

```dax
Avg Rating Score := AVERAGE(tbl_fact_coffee_review[rating_score])
```

```dax
Avg Price per 100g (USD) := AVERAGE(tbl_fact_coffee_review[price_per_100g_usd])
```

```dax
Single Origin Share := DIVIDE(CALCULATE([Total Reviews], tbl_dim_origin[is_single_origin_flag] = 1), [Total Reviews], 0)
```

```dax
Exceptional 95+ Rate := DIVIDE(CALCULATE([Total Reviews], tbl_dim_coffee_profile[rating_tier] = "Exceptional (95+)"), [Total Reviews], 0)
```

---

## Langkah 5 — Buat PivotTable & Slicers Interaktif
1. Di jendela Power Pivot, klik **Home -> PivotTable -> New Worksheet** (beri nama misal `08_PowerPivot_Interactive`).
2. Seret **Kawasan (`origin_region`)** dan **Negara Asal (`origin_country`)** ke *Rows*, serta masukkan `[Total Reviews]`, `[Avg Rating Score]`, dan `[Avg Price per 100g (USD)]` ke *Values*.
3. Klik di dalam PivotTable -> **PivotTable Analyze -> Insert Slicer**, centang:
   - `origin_region` (dari `tbl_dim_origin`)
   - `flavor_family` (dari `tbl_dim_coffee_profile`)
   - `rating_tier` (dari `tbl_dim_coffee_profile`)
   - `price_tier` (dari `tbl_dim_coffee_profile`)
   - `quarter` (dari `tbl_dim_date`)
4. Hubungkan Slicer ke semua PivotTable/PivotChart melalui **Slicer -> Report Connections**, lalu simpan workbook (`Ctrl+S`).
