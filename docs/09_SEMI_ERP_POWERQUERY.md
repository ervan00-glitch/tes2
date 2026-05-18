# 09 — Arsitektur Semi-ERP: Power Query + Data Model + DAX

> Versi v2.0 sistem ini meng-upgrade workbook dari "spreadsheet" menjadi
> **mini ERP**. Konsep kuncinya:
>
> 1. **Source of truth** dipisah dari **presentasi**.
> 2. Data jurnal di-load via **Power Query** dari sumber eksternal (CSV, SQL, API, multi-file).
> 3. Hubungan antar tabel di-modelkan di **Data Model** (Power Pivot).
> 4. Semua agregasi pakai **DAX** (lebih cepat dari SUMIFS pada dataset besar).
> 5. Multi-entitas, multi-currency, dan multi-cabang menjadi mungkin.
>
> Cocok untuk: data > 50.000 baris jurnal, multi-PT/cabang, atau jika ingin
> menggabungkan data dari aplikasi POS / accounting cloud.

---

## 1. Kapan Upgrade ke Semi-ERP?

| Indikator | Excel Native (v1.5) | Semi-ERP (v2.0) |
|---|---|---|
| Volume jurnal/tahun | < 30.000 baris | > 50.000 baris |
| Sumber data | manual entry | manual + import otomatis |
| Multi-entitas | tidak | ya |
| Multi-cabang | terbatas | native |
| Multi-currency | manual conversion | otomatis di model |
| Konsolidasi | manual paste | otomatis via PQ |
| Pengguna | 1-3 | 5-20 |
| Refresh time | < 1 detik | 3-15 detik (acceptable) |

> Anda **tidak** perlu meninggalkan v1.5. Semi-ERP adalah **lapisan tambahan**
> di atas struktur yang sama.

---

## 2. Arsitektur Tinggi

```
                ┌──────────────────────────────────┐
                │  EXTERNAL DATA SOURCES           │
                │  • CSV (POS export)              │
                │  • Excel files (multi-cabang)    │
                │  • SQL Server / MySQL            │
                │  • SharePoint List               │
                │  • Google Sheets / API           │
                └──────────────────────────────────┘
                              │
                              ▼
                ┌──────────────────────────────────┐
                │  POWER QUERY (M Language)        │
                │  • Load                          │
                │  • Clean & Transform             │
                │  • Merge / Append                │
                │  • Standarisasi format           │
                └──────────────────────────────────┘
                              │
                              ▼
                ┌──────────────────────────────────┐
                │  DATA MODEL (Power Pivot)        │
                │  Tables:                         │
                │   • dimDate    (kalender)        │
                │   • dimAccount (COA)             │
                │   • dimEntity  (multi-PT)        │
                │   • dimCurrency                  │
                │   • factJurnal (jurnal umum)     │
                │  Relationships, hierarchies      │
                └──────────────────────────────────┘
                              │
                              ▼
                ┌──────────────────────────────────┐
                │  DAX MEASURES                    │
                │  • [Total Debit]                 │
                │  • [Saldo Akhir]                 │
                │  • [Laba Bersih]                 │
                │  • [YoY %]                       │
                │  • [Time Intelligence]           │
                └──────────────────────────────────┘
                              │
                              ▼
                ┌──────────────────────────────────┐
                │  PIVOT TABLE / CHART / CUBE      │
                │  (di sheet laporan, Dashboard)   │
                └──────────────────────────────────┘
```

---

## 3. Sumber Data via Power Query

### 3.1 Skenario A — Append Multi-File CSV (Jurnal Multi-Cabang)

Setiap cabang export jurnal harian ke folder `data/jurnal/`:
```
data/jurnal/
  ├─ 2026-05_cabang_jakarta.csv
  ├─ 2026-05_cabang_surabaya.csv
  └─ 2026-05_cabang_bali.csv
```

Power Query M:

```m
let
    Sumber = Folder.Files("C:\Akuntansi\data\jurnal\"),
    FilterCSV = Table.SelectRows(Sumber, each [Extension] = ".csv"),
    AddCabang = Table.AddColumn(FilterCSV, "Cabang",
                  each Text.BetweenDelimiters([Name], "_cabang_", ".csv")),
    LoadCSV = Table.AddColumn(AddCabang, "Data",
                  each Csv.Document([Content], [Delimiter=",", Encoding=65001])),
    Promote = Table.TransformColumns(LoadCSV, {{"Data", each Table.PromoteHeaders(_)}}),
    Expand  = Table.ExpandTableColumn(Promote, "Data",
                  {"Tanggal","NoBukti","Keterangan","KodeAkun","Debit","Kredit","Ref"}),
    Pilih   = Table.SelectColumns(Expand,
                  {"Cabang","Tanggal","NoBukti","Keterangan","KodeAkun","Debit","Kredit","Ref"}),
    UbahTipe = Table.TransformColumnTypes(Pilih,
                  {{"Tanggal", type date},
                   {"Debit",   Currency.Type},
                   {"Kredit",  Currency.Type}})
in
    UbahTipe
```

Hasil: tabel `factJurnal` siap di-load ke Data Model.

### 3.2 Skenario B — Connect SQL Server

```m
let
    Source = Sql.Database("server.local", "AccDB",
                [Query="SELECT * FROM dbo.JurnalUmum WHERE Tanggal >= '2026-01-01'"]),
    UbahTipe = Table.TransformColumnTypes(Source, {{"Tanggal", type date}})
in
    UbahTipe
```

### 3.3 Skenario C — Web API / Google Sheets

```m
let
    Source = Json.Document(Web.Contents("https://api.example.com/jurnal?from=2026-01-01")),
    Data   = Source[data],
    Table  = Table.FromList(Data, Splitter.SplitByNothing()),
    Expand = Table.ExpandRecordColumn(Table, "Column1",
              {"tanggal","noBukti","kodeAkun","debit","kredit"})
in
    Expand
```

### 3.4 Tabel Pendukung yang Wajib Ada

| Query | Source | Output |
|---|---|---|
| `qCOA` | sheet `1_COA` (tblCOA) | dimAccount |
| `qEntity` | sheet `_Entity` (multi-PT) | dimEntity |
| `qCurrency` | sheet `_Currency` (kode mata uang + rate) | dimCurrency |
| `qDate` | generated (lihat §4) | dimDate |
| `qJurnal` | folder/SQL/API | factJurnal |

> Setiap query: klik kanan → *Properties* → centang "Add to Data Model" → uncheck "Load to worksheet" (hindari duplikasi).

---

## 4. Tabel Tanggal (`dimDate`)

Tabel kalender penting untuk **Time Intelligence DAX**.

### 4.1 Buat dengan Power Query M

```m
let
    StartDate = #date(2024, 1, 1),
    EndDate   = #date(2030, 12, 31),
    NumDays   = Duration.Days(EndDate - StartDate) + 1,
    DateList  = List.Dates(StartDate, NumDays, #duration(1,0,0,0)),
    ToTable   = Table.FromList(DateList, Splitter.SplitByNothing(), {"Tanggal"}),
    AddYear   = Table.AddColumn(ToTable, "Tahun", each Date.Year([Tanggal]), Int64.Type),
    AddBulan  = Table.AddColumn(AddYear, "Bulan",  each Date.Month([Tanggal]), Int64.Type),
    AddNamaBulan = Table.AddColumn(AddBulan, "NamaBulan", each Date.MonthName([Tanggal]), type text),
    AddYearMonth = Table.AddColumn(AddNamaBulan, "TahunBulan",
                       each Date.Year([Tanggal])*100 + Date.Month([Tanggal]), Int64.Type),
    AddQuarter   = Table.AddColumn(AddYearMonth, "Kuartal", each "Q" & Text.From(Date.QuarterOfYear([Tanggal])), type text),
    AddDayOfWeek = Table.AddColumn(AddQuarter, "Hari", each Date.DayOfWeekName([Tanggal]), type text),
    AddIsWeekend = Table.AddColumn(AddDayOfWeek, "IsWeekend",
                       each Date.DayOfWeek([Tanggal], Day.Monday) > 4, type logical),
    AddPeriode   = Table.AddColumn(AddIsWeekend, "PeriodeLabel",
                       each Date.ToText([Tanggal], "MMM yyyy"), type text)
in
    AddPeriode
```

### 4.2 Mark as Date Table

Di Power Pivot:
1. `Design > Mark as Date Table > Tanggal`.
2. Hubungkan `dimDate[Tanggal]` ↔ `factJurnal[Tanggal]`.

---

## 5. Data Model (Star Schema)

```
                  ┌───────────────┐
                  │   dimDate     │
                  │ Tanggal (PK)  │
                  │ Tahun         │
                  │ Bulan         │
                  │ Kuartal       │
                  └───────┬───────┘
                          │ (1:N)
                          │ Tanggal
                          ▼
┌────────────┐    ┌───────────────────┐    ┌─────────────┐
│ dimAccount │───►│   factJurnal       │◄───│ dimEntity   │
│ Kode (PK)  │    │ Tanggal (FK)       │    │ KodeEnt(PK) │
│ Nama       │    │ KodeAkun (FK)      │    │ NamaEntitas │
│ Tipe       │    │ KodeEnt (FK)       │    │ MataUang    │
│ Posisi     │    │ Debit              │    └─────────────┘
│ Level      │    │ Kredit             │
│ CALKRef    │    │ NoBukti            │
└────────────┘    │ Keterangan         │    ┌─────────────┐
                  │ User               │    │ dimCurrency │
                  │ Timestamp          │◄───│ Kode (PK)   │
                  └────────────────────┘    │ Rate        │
                                            └─────────────┘
```

**Relationships** (Power Pivot Diagram View):
- `factJurnal[Tanggal]` → `dimDate[Tanggal]` (Many to One)
- `factJurnal[KodeAkun]` → `dimAccount[Kode]`
- `factJurnal[KodeEnt]` → `dimEntity[KodeEnt]`
- `dimEntity[MataUang]` → `dimCurrency[Kode]`

> **Aturan emas star schema**: tabel fakta di tengah, tabel dimensi mengelilingi.
> Jangan buat relasi antar dimensi (snowflake) kecuali sangat perlu.

---

## 6. DAX Measures

DAX (Data Analysis Expressions) lebih cepat & ekspresif untuk agregasi.
Berikut measures inti yang menggantikan formula SUMIFS di v1.5.

### 6.1 Measures Dasar

```dax
[Total Debit] :=
SUM ( factJurnal[Debit] )

[Total Kredit] :=
SUM ( factJurnal[Kredit] )

[Net DR-CR] :=
[Total Debit] - [Total Kredit]

[Total Transaksi] :=
COUNTROWS ( factJurnal )
```

### 6.2 Saldo Akun (Smart sign by Posisi)

```dax
[Saldo Akun] :=
VAR Net = [Net DR-CR]
VAR Posisi =
    SELECTEDVALUE ( dimAccount[Posisi], "Debit" )
RETURN
    IF ( Posisi = "Debit", Net, -Net )
```

### 6.3 Saldo Berjalan / Cumulative

```dax
[Saldo Akhir s.d. Periode] :=
CALCULATE (
    [Saldo Akun],
    FILTER ( ALL ( dimDate ),
             dimDate[Tanggal] <= MAX ( dimDate[Tanggal] ) )
)
```

### 6.4 Total Pendapatan / Beban (Filter by Tipe)

```dax
[Total Pendapatan] :=
CALCULATE (
    [Total Kredit] - [Total Debit],
    dimAccount[Tipe] = "Pendapatan"
)

[Total HPP] :=
CALCULATE (
    [Total Debit] - [Total Kredit],
    dimAccount[Tipe] = "HPP"
)

[Total Beban Op] :=
CALCULATE (
    [Total Debit] - [Total Kredit],
    dimAccount[Tipe] = "Beban"
)

[Total Pendapatan Lain] :=
CALCULATE (
    [Total Kredit] - [Total Debit],
    dimAccount[Tipe] = "PendapatanLain"
)

[Total Beban Lain] :=
CALCULATE (
    [Total Debit] - [Total Kredit],
    dimAccount[Tipe] = "BebanLain"
)

[Beban Pajak] :=
CALCULATE (
    [Total Debit] - [Total Kredit],
    dimAccount[Tipe] = "Pajak"
)
```

### 6.5 Laba Bersih (Komposisi)

```dax
[Laba Kotor] :=
[Total Pendapatan] - [Total HPP]

[Laba Usaha] :=
[Laba Kotor] - [Total Beban Op]

[Laba Sebelum Pajak] :=
[Laba Usaha] + [Total Pendapatan Lain] - [Total Beban Lain]

[Laba Bersih] :=
[Laba Sebelum Pajak] - [Beban Pajak]
```

### 6.6 Time Intelligence (Comparative)

```dax
[Laba Bersih PY] :=                                    // Previous Year
CALCULATE (
    [Laba Bersih],
    SAMEPERIODLASTYEAR ( dimDate[Tanggal] )
)

[Laba Bersih PM] :=                                    // Previous Month
CALCULATE (
    [Laba Bersih],
    DATEADD ( dimDate[Tanggal], -1, MONTH )
)

[YoY %] :=
DIVIDE ( [Laba Bersih] - [Laba Bersih PY], ABS ( [Laba Bersih PY] ), 0 )

[MoM %] :=
DIVIDE ( [Laba Bersih] - [Laba Bersih PM], ABS ( [Laba Bersih PM] ), 0 )

[YTD Laba Bersih] :=
TOTALYTD ( [Laba Bersih], dimDate[Tanggal] )
```

### 6.7 Multi-Currency (Convert ke IDR)

```dax
[Debit IDR] :=
SUMX (
    factJurnal,
    factJurnal[Debit] *
    RELATED ( dimCurrency[Rate] )
)

[Kredit IDR] :=
SUMX (
    factJurnal,
    factJurnal[Kredit] *
    RELATED ( dimCurrency[Rate] )
)

[Net IDR] := [Debit IDR] - [Kredit IDR]
```

### 6.8 Rasio Keuangan

```dax
[Total Aset] :=
CALCULATE ( [Saldo Akun], dimAccount[Tipe] = "Aset" )

[Total Liab] :=
CALCULATE ( [Saldo Akun], dimAccount[Tipe] = "Liabilitas" )

[Total Ekuitas] :=
CALCULATE ( [Saldo Akun], dimAccount[Tipe] = "Ekuitas" )

[Current Ratio] :=
DIVIDE (
    CALCULATE ( [Saldo Akun],
                dimAccount[Tipe] = "Aset",
                LEFT ( dimAccount[Kode], 2 ) = "11" ),
    CALCULATE ( [Saldo Akun],
                dimAccount[Tipe] = "Liabilitas",
                LEFT ( dimAccount[Kode], 2 ) = "21" ),
    0
)

[ROE] := DIVIDE ( [Laba Bersih], [Total Ekuitas], 0 )
[ROA] := DIVIDE ( [Laba Bersih], [Total Aset], 0 )
```

### 6.9 Top N Akun (untuk dashboard)

```dax
[Saldo Akhir per Akun] :=
[Saldo Akun]

// Dipakai di Pivot: Filter > Top 5 by Saldo Akhir per Akun
```

---

## 7. Pivot Table sebagai Pengganti Sheet Laporan

Setelah model & DAX siap, **sheet laporan** (`5_LABA_RUGI`, `6_NERACA`, dll.)
bisa dibuat ulang sebagai Pivot Table (dengan Layout Tabular).

### 7.1 Pivot Laba Rugi

1. Insert Pivot Table → "From Data Model".
2. Drag `dimAccount[Tipe]` ke Rows.
3. Drag `dimAccount[Nama]` ke Rows (sub-level).
4. Drag `dimDate[Bulan]` (atau `[PeriodeLabel]`) ke Columns.
5. Drag `[Saldo Akun]` ke Values.
6. Filter `Tipe IN (Pendapatan, HPP, Beban, ...)`.
7. Style: Pivot Style Light 16 (atau custom).

### 7.2 Pivot Neraca (Side-by-side)

Agak rumit di pivot — gunakan **2 pivot table** bersanding (Aset & Liab+Ekuitas)
dengan slicer yang sama.

### 7.3 Slicer Global

`PivotTable Analyze > Insert Slicer`:
- Slicer `dimDate[Tahun]`
- Slicer `dimDate[Kuartal]`
- Slicer `dimEntity[NamaEntitas]`

Klik kanan slicer → *Report Connections* → centang **semua** pivot agar slicer
mengontrol seluruh dashboard.

### 7.4 Cube Formulas (untuk Layout Custom)

Pivot Table bagus untuk eksplorasi, tapi laporan formal butuh layout presisi.
Solusi: **CUBE functions**.

```excel
=CUBEVALUE("ThisWorkbookDataModel",
           "[Measures].[Laba Bersih]",
           "[dimDate].[Bulan].&[5]",
           "[dimDate].[Tahun].&[2026]",
           "[dimEntity].[NamaEntitas].&[PT Contoh]")
```

Cube formula di-paste di cell normal → terlihat seperti formula biasa, tapi
data dari Data Model. Cocok untuk Laba Rugi & Neraca berformat audited.

> Trick conversion: buat Pivot Table → klik `OLAP Tools > Convert to Formulas`.
> Pivot otomatis berubah jadi cube functions di tempat.

---

## 8. Konsolidasi Multi-Entitas

### 8.1 Skema

`dimEntity` berisi:

| KodeEnt | NamaEntitas | MataUang | Group |
|---|---|---|---|
| 01 | PT Induk Group | IDR | Group |
| 02 | PT Cabang Jakarta | IDR | Subsidiary |
| 03 | PT Cabang Surabaya | IDR | Subsidiary |
| 04 | Singapore Sub Pte | SGD | Foreign Sub |

### 8.2 Eliminasi Inter-Company

Tambah kolom `IsEliminate` di `factJurnal`. Saat konsolidasi, pivot dengan filter `IsEliminate=FALSE`.

### 8.3 Translasi Mata Uang

Sudah dibahas di §6.7 (`[Debit IDR]`).

### 8.4 Laporan Konsolidasi

```dax
[Laba Bersih Konsolidasi] :=
CALCULATE (
    [Laba Bersih],
    factJurnal[IsEliminate] = FALSE
)
```

---

## 9. Refresh Strategy

### 9.1 Manual Refresh

`Data > Refresh All` (Ctrl+Alt+F5).

### 9.2 Auto Refresh saat Buka

`Data > Queries & Connections > Properties > Refresh data when opening the file`.

### 9.3 Background Refresh

Centang juga "Enable background refresh" agar UI tidak freeze.

### 9.4 Scheduled Refresh (jika di-publish ke Power BI)

Untuk versi cloud: upload ke Power BI Service → On-premise gateway → Schedule refresh tiap jam/hari.

---

## 10. Performa Tips

1. **Disable preview cache** queries yang berat: Query Properties → uncheck "Allow Preview to be downloaded".
2. **Buffer table** kecil dengan `Table.Buffer(...)` di M.
3. **Native Query** ke SQL: pastikan PQ "fold" predicate ke server (klik kanan step → "View Native Query").
4. **Hindari nested SUMX** di DAX besar — gunakan variable (`VAR`).
5. **Star schema bersih** lebih cepat dari snowflake.
6. **Hapus query staging** dari Data Model jika tidak terpakai.

---

## 11. Migrasi v1.5 → v2.0

Step-by-step:

1. **Backup** workbook v1.5 dulu.
2. Buka workbook → `Data > Get Data > From Workbook` → pilih sheet `2_JURNAL_UMUM` → Load to Data Model.
3. Buat query `qCOA` dari `1_COA`.
4. Buat query `dimDate` dari M code §4.1.
5. Buat relasi di Power Pivot (Diagram View).
6. Tulis 6.1-6.9 measures di Power Pivot.
7. Replikasi laporan dengan Pivot Table / Cube formulas.
8. Update Dashboard chart agar berbasis Data Model.
9. Test refresh.
10. Pertahankan sheet jurnal manual sebagai fallback (atau kosongkan).

---

## 12. Roadmap Lanjutan

| Fitur | Tools |
|---|---|
| Multi-user real-time | SharePoint List + Power Apps |
| OCR upload faktur | Power Automate + AI Builder |
| Tax compliance (e-Faktur) | API DJP + Power Query |
| Mobile dashboard | Power BI Mobile |
| AI insight | Power BI Q&A + ChatGPT plugin |
| Audit confirmation letters | Mail merge + automated email |

---

## 13. Resource Belajar

- Microsoft Learn — *Power Query M Reference*
- Microsoft Learn — *DAX Reference*
- SQLBI — *DAX Patterns* (sangat direkomendasikan)
- *The Definitive Guide to DAX* (book) — Marco Russo & Alberto Ferrari
- *M is for (Data) Monkey* (book) — Ken Puls & Miguel Escobar

> Investasi 20 jam belajar = produktivitas analisis bertambah 10x.

---

## 14. Checklist Migrasi Semi-ERP

- [ ] Star schema sudah dibuat (1 fakta + 4-5 dimensi).
- [ ] `dimDate` di-mark as Date Table.
- [ ] Semua measure dasar sudah ditulis & validasi vs SUMIFS v1.5.
- [ ] Time intelligence (YoY, MoM, YTD) di-test.
- [ ] Pivot/cube formulas menggantikan SUMIFS.
- [ ] Slicer global terkoneksi semua pivot.
- [ ] Refresh auto on open aktif.
- [ ] Multi-currency conversion benar.
- [ ] Konsolidasi & eliminasi inter-company sudah diuji.
- [ ] Semua sheet laporan v1.5 sudah memiliki padanan di Data Model.
