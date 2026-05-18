# 07 — Dashboard KPI Interaktif

> Dashboard adalah **wajah** sistem. Pemilik bisnis biasanya tidak buka Neraca —
> mereka buka Dashboard. Dokumen ini memberi blueprint dashboard
> *executive-ready* dengan 4 KPI cards, 4 chart, panel rasio, dan slicer interaktif.

---

## 1. Layout Final Dashboard (Grid 12 kolom × 30 baris)

```
Col   B  C  D  E  F  G  H  I  J  K  L  M
Row 1 :  ░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░  (padding atas, h=8px)
Row 2 :  ████ HEADER BAR (B2:M2, h=60px) ███████████████████████████████
         "PT CONTOH SEJAHTERA — DASHBOARD KEUANGAN"        [Periode ▼]
Row 5 :  ┌── KPI 1 ──┐  ┌── KPI 2 ──┐  ┌── KPI 3 ──┐  ┌── KPI 4 ──┐
Row 6 :  │ TOT ASET  │  │ TOT EKU   │  │ LABA BSH  │  │ KAS&SETARA│
Row 7 :  │  $1.2 M   │  │  $750 K   │  │   $98 K   │  │   $210 K  │
Row 8 :  │ ▲ 4.2%YoY │  │ ▲ 6.1%YoY │  │ ▲ 12% MoM │  │ ▼ 1.8%MoM │
Row 9 :  └───────────┘  └───────────┘  └───────────┘  └───────────┘
Row 11:  ┌── CHART 1: Tren Pendapatan vs Beban (12 bulan) ──┐  ┌── CHART 2: Komposisi Aset (Donut) ──┐
Row 12:  │                                                   │  │                                       │
...      │                                                   │  │                                       │
Row 19:  └───────────────────────────────────────────────────┘  └───────────────────────────────────────┘
Row 21:  ┌── CHART 3: Cash Flow Waterfall ──┐  ┌── CHART 4: Top 5 Akun Beban (Bar) ──┐
Row 22:  │                                   │  │                                      │
...      │                                   │  │                                      │
Row 27:  └───────────────────────────────────┘  └──────────────────────────────────────┘
Row 29:  ┌── PANEL: RASIO KEUANGAN ──┐  ┌── PANEL: NAVIGASI ──┐  ┌── PANEL: STATUS ──┐
Row 30:  │ Current Ratio   2.14      │  │  ▸ Jurnal Umum      │  │ ● BALANCED        │
Row 31:  │ Debt-to-Equity  0.45      │  │  ▸ Buku Besar       │  │ Last Update:      │
...      │ ROE             13.1%     │  │  ▸ Laba Rugi        │  │  18-May 14:22     │
Row 35:  │ ROA              8.2%     │  │  ▸ Neraca           │  │ ● ALL CHECKS PASS │
         └───────────────────────────┘  └─────────────────────┘  └───────────────────┘
Row 37:  Footer: PT Contoh Sejahtera | Versi v1.5 | Dibuat: 18-May-2026
```

Lebar kolom yang disarankan:
- Kolom A & N: width = 2 (padding samping).
- Kolom B-M: width = 12 (12 kolom konten dengan grid 12).

---

## 2. KPI Cards (Detail)

### 2.1 Cell Spec per Card

Card 1 (Total Aset) menempati **B5:D9** (3 kolom × 5 baris, di-merge per komponen):

| Cell | Komponen | Format |
|---|---|---|
| `B5:D5` | (kosong, tinggi 6px) | spacer |
| `B6:D6` | Caption "TOTAL ASET" | font 9pt, gray-500, uppercase, letter-spacing |
| `B7:D7` | Value (formula) | font 22pt, bold, navy-900 |
| `B8` | Symbol ▲▶▼ | font 12pt, color dinamis |
| `C8:D8` | Delta % + label | font 9pt, color dinamis |
| `B9:D9` | (kosong, spacer) | tinggi 6px |

Border: `gray-200` 1pt di sekeliling B5:D9. Background: white.

### 2.2 Formula

| Cell | Formula |
|---|---|
| `B6` | `="TOTAL ASET"` (atau static text dengan styling) |
| `B7` | `='6_NERACA'!D21` (format Accounting tanpa simbol mata uang besar) |
| `B8` | `=IF(C8>0.001,"▲",IF(C8<-0.001,"▼","▶"))` |
| `C8` | `=IFERROR(('6_NERACA'!D21-'6_NERACA'!E21)/'6_NERACA'!E21, 0)` (format `0.0%`) |
| `D8` | `=IF(C8>0,"naik vs periode lalu", IF(C8<0,"turun vs periode lalu","flat"))` |

Conditional Formatting `B8` dan `C8`:
- Value ≥ 0.001 → font color `#2E7D32` (green-600), bold.
- Value ≤ -0.001 → font color `#C62828` (red-600), bold.
- Else → font color `#7A8A99` (gray-500).

### 2.3 4 KPI Cards (Sheet `0_DASHBOARD`)

| Card | Caption | Value Source | Delta Source |
|---|---|---|---|
| 1 | TOTAL ASET | `'6_NERACA'!D21` | `('6_NERACA'!D21-'6_NERACA'!E21)/'6_NERACA'!E21` |
| 2 | TOTAL EKUITAS | `'6_NERACA'!I29` | `('6_NERACA'!I29-'6_NERACA'!J29)/'6_NERACA'!J29` |
| 3 | LABA BERSIH | `'5_LABA_RUGI'!D26` | `('5_LABA_RUGI'!D26-'5_LABA_RUGI'!E26)/ABS('5_LABA_RUGI'!E26)` |
| 4 | KAS & SETARA | `'6_NERACA'!D10` | `('6_NERACA'!D10-'6_NERACA'!E10)/'6_NERACA'!E10` |

> Posisi (kolom): Card1=B-D, Card2=E-G, Card3=H-J, Card4=K-M.

---

## 3. Chart 1 — Tren Pendapatan vs Beban (Line, 12 Bulan)

### 3.1 Data Source — Sheet `_PeriodLog` (hidden)

Sudah disiapkan di Dok. 06 §9. Tambah 2 kolom:

| Kolom | Header | Formula |
|---|---|---|
| A | Bulan | tanggal akhir bulan |
| G | Pendapatan | `=SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], "4*", tblJurnal[Tanggal], ">="&EOMONTH(A2,-1)+1, tblJurnal[Tanggal], "<="&A2) - SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], "4*", tblJurnal[Tanggal], ">="&EOMONTH(A2,-1)+1, tblJurnal[Tanggal], "<="&A2)` |
| H | Beban | `=SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], "5*", tblJurnal[Tanggal], ...) + SUMIFS(...,"6*",...) + SUMIFS(...,"8*",...)` |
| I | Laba Bulan | `=G2-H2` |

### 3.2 Membuat Chart

1. Pilih `_PeriodLog!A1:I13`.
2. `Insert > Charts > Line with Markers`.
3. Style: gunakan style minimal (no gridline, no axis title, axis label 9pt gray).
4. Series:
   - "Pendapatan" → garis solid navy-700, marker bulat 5px.
   - "Beban" → garis solid amber-500, marker bulat 5px.
   - "Laba Bulan" → garis dash green-600, marker kotak 4px (di sumbu kanan/secondary axis).
5. Pindahkan chart ke sheet `0_DASHBOARD`, anchor di range `B11:G19`.
6. Klik kanan chart → *Move Chart* → `Object in: 0_DASHBOARD`.
7. Klik kanan chart frame → *Format Chart Area* → No Fill, No Border.

**Tips UX**: aktifkan **smooth line** di Format Data Series untuk look modern.

---

## 4. Chart 2 — Komposisi Aset (Donut)

### 4.1 Data Source

Buat blok bantu di sheet `0_DASHBOARD` (cell `O11:P15`, lalu di-hide):

| Kategori | Saldo |
|---|---|
| Kas & Setara | `='6_NERACA'!D10` |
| Piutang Usaha | `='6_NERACA'!D11` |
| Persediaan | `='6_NERACA'!D12` |
| Aset Tetap | `='6_NERACA'!D17` |
| Aset Lain | `='6_NERACA'!D13+'6_NERACA'!D18` |

### 4.2 Membuat Chart

1. Pilih `O11:P15`.
2. `Insert > Pie > Donut`.
3. Donut hole size = 60% (chart options).
4. Color palette: gradasi navy → teal → gray → amber.
5. Tambah **center label** dengan teks box: "Total Aset $1.2M" (formula `=TEXT('6_NERACA'!D21,"$#,##0")`).
6. Posisi: anchor `H11:M19` di `0_DASHBOARD`.

---

## 5. Chart 3 — Cash Flow Waterfall

### 5.1 Data Source (Cell `_PeriodLog!K2:L8`)

| Label | Value |
|---|---|
| Kas Awal | `='7_ARUS_KAS'!D33` |
| Operasi | `='7_ARUS_KAS'!D18` |
| Investasi | `='7_ARUS_KAS'!D24` |
| Pendanaan | `='7_ARUS_KAS'!D30` |
| Kas Akhir | `='7_ARUS_KAS'!D34` |

### 5.2 Membuat Chart

1. Pilih data → `Insert > Insert Waterfall Chart`.
2. Klik kanan bar "Kas Awal" & "Kas Akhir" → *Set as Total*.
3. Color increase = green-600, decrease = red-600, total = navy-700.
4. Anchor di `B21:G27`.

---

## 6. Chart 4 — Top 5 Beban (Horizontal Bar)

### 6.1 Data Source

Sheet `_TopBeban` (hidden) atau di area helper dashboard `O21:P26`:

```excel
O21:  "Akun"        P21:  "Saldo"
O22:  =INDEX(top5Names, 1)
P22:  =INDEX(top5Values, 1)
... sampai baris 26
```

dengan formula spill (Excel 365):
```excel
top5 (helper di N22):
=LET(
  beban, FILTER(tblCOA[Kode], (LEFT(tblCOA[Kode],1)="6")*(tblCOA[Level]=4)*(tblCOA[Aktif]=TRUE)),
  saldo, BYROW(beban, LAMBDA(k,
            SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], k,
                   tblJurnal[Tanggal], ">="&nrPeriodeAwal,
                   tblJurnal[Tanggal], "<="&nrPeriodeAkhir) -
            SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], k,
                   tblJurnal[Tanggal], ">="&nrPeriodeAwal,
                   tblJurnal[Tanggal], "<="&nrPeriodeAkhir))),
  data, HSTACK(beban, saldo),
  sorted, SORT(data, 2, -1),
  TAKE(sorted, 5)
)
```

Lalu chart bar horizontal dari range yang spill.

### 6.2 Membuat Chart

1. Pilih data 5 baris.
2. `Insert > Bar > Clustered Bar`.
3. Sort largest at top (`Format Axis > Categories in reverse order`).
4. Color: gradient navy.
5. Anchor di `H21:M27`.

---

## 7. Slicer / Filter Interaktif

### 7.1 Pilih Periode

Cell `K3` (di header bar):
- Data Validation → List → daftar periode dari kolom `_PeriodLog[Bulan]` dengan format `mmm-yyyy`.
- Saat user pilih bulan baru, **VBA `Worksheet_Change`** menulis tanggal awal & akhir bulan ke `nrPeriodeAwal` & `nrPeriodeAkhir`:

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Me.Range("K3")) Is Nothing Then
        On Error Resume Next
        Dim tglAkhir As Date
        tglAkhir = WorksheetFunction.EoMonth(DateValue("01-" & Target.Value), 0)
        Application.EnableEvents = False
        Sheets("10_PARAM").Range("B5").Value = DateSerial(Year(tglAkhir), Month(tglAkhir), 1)
        Sheets("10_PARAM").Range("B6").Value = tglAkhir
        Application.EnableEvents = True
    End If
End Sub
```

### 7.2 Mode Komparasi (MoM / YoY)

Cell `M3` dropdown: `MoM`, `YoY`, `YTD`, `Custom` → mengontrol `nrPembAwal/Akhir` (Dok. 06 §5.3).

### 7.3 Slicer untuk Pivot (jika menggunakan Power Query)

Lihat dok. 09 — Power Pivot mendukung native slicer yang lebih kuat & cantik.

---

## 8. Sparkline (Mini Chart in Cell)

Sparkline membuat dashboard makin "executive". Letakkan di sebelah angka KPI.

### 8.1 Sparkline di KPI Cards

Misal di `D7` (di bawah angka Total Aset):
1. Pilih cell `D7`.
2. `Insert > Sparklines > Line`.
3. Data range: `_PeriodLog!B2:B13` (12 bulan Total Aset).
4. Style: high point = green, low point = red, line color navy-700, weight 1pt.

Ulangi untuk 4 KPI cards.

### 8.2 Sparkline di Tabel Neraca Saldo

Tambah kolom `L` "Tren 12B" di sheet `4_NERACA_SALDO`:
- Data range: helper sheet `_AccountTrend` yang menyimpan saldo per akun per bulan.
- Buat sparkline group (per row).

---

## 9. Conditional Formatting Visual

### 9.1 Status Pill di Dashboard

Cell `K30` (panel Status):
```excel
=IF(LEFT('_CHECK'!B11,12)="● ALL CHECKS","● ALL CHECKS PASSED","● CHECK FAILED")
```

CF rules:
- Text contains "PASSED" → bg green-600, font white, bold, kotak.
- Text contains "FAILED" → bg red-600, font white, bold.

### 9.2 Data Bar di Tabel

Pilih kolom Saldo Akhir di `4_NERACA_SALDO`:
- `Home > Conditional Formatting > Data Bars > Solid Fill (navy)`.
- Show Bar Only? No (tetap tampilkan angka).
- Min value = 0, Max = automatic.

### 9.3 Icon Set untuk Delta

Pilih kolom Delta % di Dashboard:
- `Conditional Formatting > Icon Sets > 3 Triangles`.
- Threshold: `>0` triangle up, `=0` flat, `<0` triangle down.

---

## 10. Panel Navigasi (Quick Links)

Cell range `H30:I35`:

| Cell | Formula |
|---|---|
| `H30` | `=HYPERLINK("#'2_JURNAL_UMUM'!A1","▸ Jurnal Umum")` |
| `H31` | `=HYPERLINK("#'3_BUKU_BESAR'!A1","▸ Buku Besar")` |
| `H32` | `=HYPERLINK("#'4_NERACA_SALDO'!A1","▸ Neraca Saldo")` |
| `H33` | `=HYPERLINK("#'5_LABA_RUGI'!A1","▸ Laba Rugi")` |
| `I30` | `=HYPERLINK("#'6_NERACA'!A1","▸ Neraca")` |
| `I31` | `=HYPERLINK("#'7_ARUS_KAS'!A1","▸ Arus Kas")` |
| `I32` | `=HYPERLINK("#'8_CALK'!A1","▸ CALK")` |
| `I33` | `=HYPERLINK("#'1_COA'!A1","▸ COA")` |

Atau gunakan **shape buttons** dengan VBA (lihat dok. 08 §1.3).

Styling hyperlink: font Segoe UI 11pt navy-700 underline; on hover (manual via theme color) slight bg.

---

## 11. Panel Rasio Keuangan

Cell range `K30:M35`:

| Cell K | Cell L | Cell M (Indikator) |
|---|---|---|
| Current Ratio | `=IFERROR('6_NERACA'!D14/'6_NERACA'!I14,0)` | `=IF(L30>=2,"●",IF(L30>=1,"●","●"))` (CF color) |
| Debt-to-Equity | `=IFERROR('6_NERACA'!I21/'6_NERACA'!I29,0)` | benchmark < 1 |
| ROE | `=IFERROR('5_LABA_RUGI'!D26/'6_NERACA'!I29,0)` | benchmark ≥ 10% |
| ROA | `=IFERROR('5_LABA_RUGI'!D26/'6_NERACA'!D21,0)` | benchmark ≥ 5% |
| GP Margin | `=IFERROR('5_LABA_RUGI'!D14/'5_LABA_RUGI'!D11,0)` | bench ≥ 30% |
| NP Margin | `=IFERROR('5_LABA_RUGI'!D26/'5_LABA_RUGI'!D11,0)` | bench ≥ 8% |

CF di kolom M: green ≥ benchmark, amber 50-99% benchmark, red < 50%.

---

## 12. Header Bar (Top of Dashboard)

Cell `B2:M2` (merged), tinggi 60px, fill `navy-900`, font white.

```excel
=nrEntitas & "  —  DASHBOARD KEUANGAN" & CHAR(10) &
 "Periode: " & TEXT(nrPeriodeAwal,"dd mmm yyyy") & " s.d. " & TEXT(nrPeriodeAkhir,"dd mmm yyyy")
```

Format: Wrap text ON, vertical alignment middle, horizontal left, indent 1.

Logo: `Insert > Picture > This Device` di kiri atas (B2 area).

---

## 13. Print Layout (Dashboard sebagai PDF)

Dashboard jarang dicetak, tapi sering di-PDF kan untuk laporan bulanan.

1. Page Setup → Landscape, A3 (atau A4 dengan scaling 70%).
2. Print Area = `B2:M37`.
3. Hide gridlines & headings.
4. `File > Export > Create PDF/XPS`.

---

## 14. Performance Tips

- Hindari `INDIRECT` & `OFFSET` (volatile — re-compute pada setiap perubahan).
- Gunakan **Manual Calculation** mode jika dataset besar: `Formulas > Calculation Options > Manual`. User tekan `F9` untuk refresh dashboard.
- Cache: jika data > 50.000 baris jurnal, ganti formula array → **Power Query** (dok. 09).
- Chart: gunakan dynamic range names (`OFFSET` di chart series) **hanya** jika perlu — biasanya cukup tabel + formula.

---

## 15. Aksesibilitas

- Kontras teks vs background min 4.5:1.
- Jangan gunakan **warna sebagai satu-satunya** indikator (tambah ikon/teks).
- Font min 9pt.
- Label chart wajib (jangan rely on color).

---

## 16. Checklist Dashboard

- [ ] Header bar dengan nama entitas & periode.
- [ ] 4 KPI cards lengkap dengan delta indicator.
- [ ] Tren 12 bulan (line chart).
- [ ] Komposisi aset (donut).
- [ ] Waterfall arus kas.
- [ ] Top 5 beban (bar).
- [ ] Panel rasio dengan CF benchmark.
- [ ] Panel navigasi hyperlink.
- [ ] Status balance & last update.
- [ ] Sparkline pada KPI cards.
- [ ] Slicer periode (cell K3).
- [ ] Print area & PDF-ready.
- [ ] Sheet `_PeriodLog` & `_TopBeban` di-hide.
