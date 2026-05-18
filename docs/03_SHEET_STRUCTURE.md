# 03 — Struktur Sheet & Kolom (Definisi Teknis)

> Dokumen ini adalah **kontrak data** antar sheet. Setiap kolom, named range, dan
> Excel Table di-spesifikasikan secara deterministik agar formula di Dokumen 04
> dapat dipasang **tanpa modifikasi**.

---

## 0. Konvensi

- **Excel Table** menggunakan prefix `tbl` (`tblCOA`, `tblJurnal`, ...).
- **Named range** menggunakan prefix `nr` (`nrPeriodeAwal`, `nrPeriodeAkhir`).
- **Reference parameter** disimpan di sheet `10_PARAM` (range `B2:B20`) → diberi nama agar mudah dipakai di mana saja.
- **Notasi cell**: `Sheet!Cell` mengikuti standar Excel.
- **Excel 365** diasumsikan (XLOOKUP, FILTER, LET, LAMBDA tersedia).
- Untuk Excel 2019/legacy: alternatif IFERROR + INDEX/MATCH disediakan di Dokumen 04.

---

## 1. Sheet `10_PARAM` (Master Parameter)

Letakkan di sheet **paling kanan**, di-hide bila perlu. Diakses oleh semua sheet.

| Cell | Label | Value (contoh) | Named Range |
|---|---|---|---|
| A2 | Nama Entitas | PT Contoh Sejahtera | `nrEntitas` (=`10_PARAM!$B$2`) |
| A3 | NPWP | 01.234.567.8-901.000 | `nrNPWP` |
| A4 | Mata Uang | IDR | `nrCurrency` |
| A5 | Periode Aktif (Awal) | 2026-05-01 | `nrPeriodeAwal` |
| A6 | Periode Aktif (Akhir) | 2026-05-31 | `nrPeriodeAkhir` |
| A7 | Periode Pembanding (Awal) | 2026-04-01 | `nrPembAwal` |
| A8 | Periode Pembanding (Akhir) | 2026-04-30 | `nrPembAkhir` |
| A9 | Tarif Pajak Badan | 22% | `nrTarifPajak` |
| A10 | Last Closed Period | 2026-04-30 | `nrLastClosed` |
| A11 | Versi Sistem | v1.5 | `nrVersi` |
| A12 | Default User | Admin | `nrDefaultUser` |

**Cara membuat named range**: pilih cell B2 → ketik `nrEntitas` di Name Box (kiri formula bar) → Enter.

---

## 2. Sheet `1_COA` — Tabel `tblCOA`

> Sudah dijabarkan di Dokumen 02. Ringkasan kolom:

| # | Kolom Header | Lebar | Tipe | Validation |
|---|---|---|---|---|
| 1 | `Kode` | 10 | Text | unik |
| 2 | `Level` | 7 | Integer | 1..4 |
| 3 | `Parent` | 10 | Text | harus ada di kolom Kode atau kosong (level 1) |
| 4 | `Nama` | 35 | Text | wajib |
| 5 | `Tipe` | 16 | Enum | list di bawah |
| 6 | `Posisi` | 10 | Enum | Debit/Kredit |
| 7 | `IsHeader` | 10 | Bool | TRUE/FALSE |
| 8 | `MapNeraca` | 35 | Text |   |
| 9 | `MapLR` | 35 | Text |   |
| 10 | `MapAK` | 35 | Text |   |
| 11 | `CALKRef` | 10 | Text | format `CALK-#` |
| 12 | `SaldoAwalDr` | 16 | Number | format Accounting |
| 13 | `SaldoAwalCr` | 16 | Number | format Accounting |
| 14 | `Aktif` | 8 | Bool | TRUE/FALSE |

**Named range turunan:**
```excel
nrKodeAkunAktif   = FILTER(tblCOA[Kode], (tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
nrNamaAkunAktif   = FILTER(tblCOA[Nama], (tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
nrAllKodeAkun     = tblCOA[Kode]
```

**Conditional formatting** (di kolom Nama):
- Indent dinamis: `=Format Cells > Alignment > Indent` ditentukan oleh kolom Level
  → buat 4 rule CF (Level=1 indent 0, Level=2 indent 1, ...) atau pakai LAMBDA.

---

## 3. Sheet `2_JURNAL_UMUM` — Tabel `tblJurnal`

### 3.1 Layout Sheet

```
Row 1   :  (kosong, padding atas tinggi 8 px)
Row 2   :  H1 "JURNAL UMUM"           (merge B2:K2)
Row 3   :  Periode label & dropdown   (merge B3:E3 / F3:H3)
Row 4   :  STATUS BALANCE (merge B4:K4) — formula besar
Row 5   :  (kosong / pemisah)
Row 6   :  Header tabel (Tgl, NoBukti, ...)
Row 7+  :  Data tabel tblJurnal
```

### 3.2 Status Bar (Row 4) — Cell `B4`

```excel
=LET(
  d, SUM(tblJurnal[Debit]),
  k, SUM(tblJurnal[Kredit]),
  IF(ROUND(d-k,2)=0,
     "● BALANCED   |   Total Dr: " & TEXT(d,"#,##0") & "   Total Cr: " & TEXT(k,"#,##0") & "   Selisih: -",
     "● UNBALANCED |   Total Dr: " & TEXT(d,"#,##0") & "   Total Cr: " & TEXT(k,"#,##0") & "   Selisih: " & TEXT(d-k,"#,##0;[Red]-#,##0")
  )
)
```

> Beri Conditional Formatting di B4: jika `LEFT(B4,11)="● BALANCED"` → bg hijau; lainnya → bg merah.

### 3.3 Kolom `tblJurnal`

| # | Kolom | Lebar | Tipe | Validasi | Catatan |
|---|---|---|---|---|---|
| 1 | `Tanggal` | 12 | Date | `>=nrPeriodeAwal` & `<=nrPeriodeAkhir` (atau warning jika di luar) | format `dd-mmm-yyyy` |
| 2 | `NoBukti` | 12 | Text | unik per voucher (boleh berulang antar baris satu voucher) | format `JV-2026-05-001` |
| 3 | `Keterangan` | 40 | Text | wajib | |
| 4 | `KodeAkun` | 10 | Text | list `nrKodeAkunAktif` | dropdown |
| 5 | `NamaAkun` | 30 | Formula | (read-only, auto) | `=IFERROR(XLOOKUP([@KodeAkun],tblCOA[Kode],tblCOA[Nama]),"")` |
| 6 | `Debit` | 16 | Number | ≥ 0 | format Accounting |
| 7 | `Kredit` | 16 | Number | ≥ 0 | format Accounting |
| 8 | `Ref` | 12 | Text | wajib | nomor dokumen pendukung (mis. `INV-201`) |
| 9 | `User` | 12 | Text | wajib | otomatis terisi via VBA (`Application.UserName`) |
| 10 | `Timestamp` | 18 | DateTime | auto | otomatis terisi via VBA `Now()` saat insert |
| 11 | `Status` | 10 | Enum | `Draft / Posted / Closed` | default `Posted`. Jika periode sudah ditutup → `Closed` |

**Validation tambahan (Conditional Formatting):**
- Baris dengan `Debit > 0 AND Kredit > 0` → highlight **merah** (anomali, biasanya salah input).
- Baris dengan `Debit = 0 AND Kredit = 0` → highlight **abu-abu**.
- Baris di luar periode aktif → background `amber-100` & icon ⚠.

**Validasi voucher (advanced)** — boleh di Conditional Formatting, baris kuning jika:
```excel
=SUMIFS(tblJurnal[Debit],  tblJurnal[NoBukti],[@NoBukti])
 <> SUMIFS(tblJurnal[Kredit], tblJurnal[NoBukti],[@NoBukti])
```

### 3.4 Auto-numbering NoBukti (formula opsional)

Di cell B4 sheet (atau di kolom helper), nilai default berikutnya:
```excel
=LET(
  prefix, "JV-" & TEXT(nrPeriodeAwal,"yyyy-mm") & "-",
  last, IFERROR(MAX(IF(LEFT(tblJurnal[NoBukti],LEN(prefix))=prefix,
                       --MID(tblJurnal[NoBukti],LEN(prefix)+1,4))),0),
  prefix & TEXT(last+1,"000")
)
```
Tampilkan di cell `B3` sebagai *suggested next No. Bukti*.

---

## 4. Sheet `3_BUKU_BESAR` — Filter Per Akun

### 4.1 Layout

```
Row 2   : Judul "BUKU BESAR"
Row 3   : Pilih Kode Akun       [dropdown: cell C3]
          Periode Awal          [date: cell F3]
          Periode Akhir         [date: cell I3]
          Nama Akun (auto)      [cell C4]  ← XLOOKUP dari C3
Row 5   : Saldo Awal | Mut. Dr | Mut. Cr | Saldo Akhir  (4 KPI mini)
Row 7   : Header tabel
Row 8+  : Hasil dynamic-array (FILTER + SORT)
```

### 4.2 Cell-spec

| Cell | Isi | Formula |
|---|---|---|
| C3 | Kode Akun (input) | data validation `=nrKodeAkunAktif` |
| F3 | Periode Awal (input) | default `=nrPeriodeAwal` |
| I3 | Periode Akhir (input) | default `=nrPeriodeAkhir` |
| C4 | Nama Akun (auto) | `=IFERROR(XLOOKUP(C3,tblCOA[Kode],tblCOA[Nama]),"")` |
| C5 | Saldo Awal (auto) | (lihat dok. 04) |
| F5 | Mutasi Dr (auto) | `=SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun],C3, tblJurnal[Tanggal],">="&F3, tblJurnal[Tanggal],"<="&I3)` |
| H5 | Mutasi Cr (auto) | `=SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun],C3, tblJurnal[Tanggal],">="&F3, tblJurnal[Tanggal],"<="&I3)` |
| J5 | Saldo Akhir | (lihat dok. 04) |
| B7..G7 | Header tabel | `Tgl`, `NoBukti`, `Keterangan`, `Debit`, `Kredit`, `Saldo` |
| B8 | Spill — semua transaksi akun terpilih | (FILTER + SORT, lihat dok. 04) |

> Kolom `Saldo` (running balance) memerlukan **scan** yang sulit dilakukan dengan FILTER murni →
> gunakan `SCAN` (Excel 365) atau formula array klasik. Lihat Dokumen 04 §BB.

---

## 5. Sheet `4_NERACA_SALDO` — Trial Balance

### 5.1 Layout

Sheet ini **mirror** dari `tblCOA[Kode, Nama]` ditambah kolom mutasi & saldo akhir.

| Col | Header | Sumber |
|---|---|---|
| B | `Kode` | `=tblCOA[Kode]` (spill) atau diketik manual |
| C | `Nama` | `=XLOOKUP(B,tblCOA[Kode],tblCOA[Nama])` |
| D | `Tipe` | `=XLOOKUP(B,tblCOA[Kode],tblCOA[Tipe])` |
| E | `Posisi` | `=XLOOKUP(B,tblCOA[Kode],tblCOA[Posisi])` |
| F | `S.Awal Dr` | `=XLOOKUP(B,tblCOA[Kode],tblCOA[SaldoAwalDr],0)` |
| G | `S.Awal Cr` | `=XLOOKUP(B,tblCOA[Kode],tblCOA[SaldoAwalCr],0)` |
| H | `Mut. Dr` | `=SUMIFS(tblJurnal[Debit],tblJurnal[KodeAkun],B, tblJurnal[Tanggal],">="&nrPeriodeAwal, tblJurnal[Tanggal],"<="&nrPeriodeAkhir)` |
| I | `Mut. Cr` | `=SUMIFS(tblJurnal[Kredit],tblJurnal[KodeAkun],B, tblJurnal[Tanggal],">="&nrPeriodeAwal, tblJurnal[Tanggal],"<="&nrPeriodeAkhir)` |
| J | `S.Akh Dr` | (lihat dok. 04) |
| K | `S.Akh Cr` | (lihat dok. 04) |

Baris terakhir (TOTAL): jumlahkan F..K. Status BALANCED jika `Σ(F)=Σ(G)` dan `Σ(J)=Σ(K)`.

> **Trick**: Lebih baik tabel ini berisi *semua* akun (Level 1-4) → header akan otomatis terisi
> via formula yang sama (akun header tidak punya transaksi sehingga Mutasi=0, namun
> SaldoAwal-nya = sum anak). Penjumlahan header bisa dihitung ulang oleh formula khusus
> menggunakan `LEFT(Kode, ...)`. Untuk mempermudah, **letakkan hanya akun Level 4** di
> tabel ini, lalu di Neraca dan LR lakukan agregasi via prefix kode.

---

## 6. Sheet `5_LABA_RUGI`

### 6.1 Struktur Baris (Template)

| Row | Cell A | Cell B (Label) | Cell C (Note) | Cell D (Periode Ini) | Cell E (Periode Lalu) |
|---|---|---|---|---|---|
| 2 |   | LAPORAN LABA RUGI |   |   |   |
| 3 |   | =nrEntitas |   |   |   |
| 4 |   | =TEXT(nrPeriodeAwal,"dd-mmm-yyyy")&" s.d. "&TEXT(nrPeriodeAkhir,"dd-mmm-yyyy") | | | |
| 6 |   | (header tabel) | Note | Periode Ini | Periode Lalu |
| 8 |   | **PENDAPATAN** |   |   |   |
| 9 |   | Penjualan Bruto | CALK-1 | =formula | =formula |
| 10|   | (Retur & Diskon) | CALK-1 | =formula | =formula |
| 11|   | Pendapatan Bersih |   | =D9+D10 | =E9+E10 |
| 13|   | **BEBAN POKOK PENJUALAN** | CALK-2 | =formula | =formula |
| 14|   | LABA KOTOR |   | =D11+D13 | =E11+E13 |
| 16|   | **BEBAN OPERASIONAL** |   |   |   |
| 17|   | Beban Penjualan | CALK-3 | =formula | =formula |
| 18|   | Beban Adm. & Umum | CALK-3 | =formula | =formula |
| 19|   | Total Beban Operasional |   | =SUM(D17:D18) | =SUM(E17:E18) |
| 20|   | LABA USAHA |   | =D14+D19 | =E14+E19 |
| 22|   | Pendapatan Lain | CALK-5 | =formula | =formula |
| 23|   | Beban Lain | CALK-5 | =formula | =formula |
| 24|   | LABA SEBELUM PAJAK |   | =D20+D22+D23 | =E20+E22+E23 |
| 25|   | Beban Pajak | CALK-6 | =formula | =formula |
| 26|   | **LABA BERSIH** |   | =D24+D25 | =E24+E25 |

> Formula spesifik per cell ada di Dokumen 04 §LR.

### 6.2 Styling

- Row 8, 13, 16, 26 → **bold**, uppercase.
- Row 11, 14, 19, 20, 24 → border-top tipis.
- Row 26 → border-top **double** (garis Laba Bersih).
- Kolom Note (C) → font ukuran 9pt, color `gray-500`, hyperlink ke sheet `8_CALK!CALK-#`.

---

## 7. Sheet `6_NERACA` — Posisi Keuangan

### 7.1 Layout 2 Kolom Bersanding

```
Block Kiri  (B..E):  ASET
Block Kanan (G..J): LIABILITAS & EKUITAS
```

### 7.2 Block Kiri (Aset)

| Row | B | C | D | E |
|---|---|---|---|---|
| 8 | **ASET** | Note | Saldo Ini | Saldo Lalu |
| 9 | Aset Lancar |   |   |   |
| 10 |   Kas & Setara Kas | CALK-7 | =formula | =formula |
| 11 |   Piutang Usaha (neto) | CALK-8 | =formula | =formula |
| 12 |   Persediaan | CALK-9 | =formula | =formula |
| 13 |   Beban Dibayar Dimuka | CALK-9 | =formula | =formula |
| 14 |   Total Aset Lancar |   | =SUM(D10:D13) | =SUM(E10:E13) |
| 16 | Aset Tidak Lancar |   |   |   |
| 17 |   Aset Tetap (neto) | CALK-10 | =formula | =formula |
| 18 |   Aset Tidak Berwujud (neto) | CALK-10 | =formula | =formula |
| 19 |   Total Aset Tidak Lancar |   | =SUM(D17:D18) | =SUM(E17:E18) |
| 21 | **TOTAL ASET** |   | =D14+D19 | =E14+E19 |

### 7.3 Block Kanan (Liabilitas + Ekuitas)

| Row | G | H | I | J |
|---|---|---|---|---|
| 8 | **LIABILITAS & EKUITAS** | Note | Saldo Ini | Saldo Lalu |
| 9 | Liabilitas Jangka Pendek |   |   |   |
| 10 |   Hutang Usaha | CALK-11 | =formula | =formula |
| 11 |   Hutang Bank Jk. Pendek | CALK-11 | =formula | =formula |
| 12 |   Hutang Pajak | CALK-12 | =formula | =formula |
| 13 |   Beban YMH Dibayar | CALK-11 | =formula | =formula |
| 14 |   Total Liab. Jk. Pendek |   | =SUM(I10:I13) | =SUM(J10:J13) |
| 16 | Liabilitas Jangka Panjang |   |   |   |
| 17 |   Hutang Bank Jk. Panjang | CALK-13 | =formula | =formula |
| 18 |   Hutang Leasing | CALK-13 | =formula | =formula |
| 19 |   Imbalan Pasca Kerja | CALK-13 | =formula | =formula |
| 20 |   Total Liab. Jk. Panjang |   | =SUM(I17:I19) | =SUM(J17:J19) |
| 21 | **TOTAL LIABILITAS** |   | =I14+I20 | =J14+J20 |
| 23 | **EKUITAS** |   |   |   |
| 24 |   Modal Disetor | CALK-14 | =formula | =formula |
| 25 |   Tambahan Modal | CALK-14 | =formula | =formula |
| 26 |   Saldo Laba Ditahan | CALK-14 | =formula | =formula |
| 27 |   Laba Tahun Berjalan | CALK-14 | ='5_LABA_RUGI'!D26 | ='5_LABA_RUGI'!E26 |
| 28 |   (Prive / Dividen) | CALK-14 | =formula | =formula |
| 29 |   Total Ekuitas |   | =SUM(I24:I28) | =SUM(J24:J28) |
| 31 | **TOTAL LIAB. + EKUITAS** |   | =I21+I29 | =J21+J29 |

### 7.4 Status Balance

Cell `B33`:
```excel
=LET(
  selisih, D21 - I31,
  IF(ROUND(selisih,2)=0,
     "● BALANCED  (Selisih: 0)",
     "● UNBALANCED  (Selisih: " & TEXT(selisih,"#,##0;[Red]-#,##0") & ")")
)
```

---

## 8. Sheet `7_ARUS_KAS`

### 8.1 Struktur

| Row | Label | Note | Saldo |
|---|---|---|---|
| 8 | **AKTIVITAS OPERASI** |   |   |
| 9 | Laba Bersih | CALK-15 | ='5_LABA_RUGI'!D26 |
| 10 | (+) Beban Penyusutan | CALK-15 | =formula |
| 11 | (+) Beban Amortisasi | CALK-15 | =formula |
| 12 | (-) Δ Piutang Usaha | CALK-15 | =formula |
| 13 | (-) Δ Persediaan | CALK-15 | =formula |
| 14 | (-) Δ Beban Dibayar Dimuka | CALK-15 | =formula |
| 15 | (+) Δ Hutang Usaha | CALK-15 | =formula |
| 16 | (+) Δ Beban YMH Dibayar | CALK-15 | =formula |
| 17 | (+) Δ Hutang Pajak | CALK-15 | =formula |
| 18 | Kas Bersih dari Operasi |   | =SUM(D9:D17) |
| 20 | **AKTIVITAS INVESTASI** |   |   |
| 21 | (-) Pembelian Aset Tetap | CALK-16 | =formula |
| 22 | (+) Penjualan Aset Tetap | CALK-16 | =formula |
| 23 | (-) Pembelian Aset Tdk Berwujud | CALK-16 | =formula |
| 24 | Kas Bersih dari Investasi |   | =SUM(D21:D23) |
| 26 | **AKTIVITAS PENDANAAN** |   |   |
| 27 | (+) Penambahan Modal | CALK-17 | =formula |
| 28 | (+) Pinjaman Bank Baru | CALK-17 | =formula |
| 29 | (-) Pembayaran Dividen | CALK-17 | =formula |
| 30 | Kas Bersih dari Pendanaan |   | =SUM(D27:D29) |
| 32 | KENAIKAN (PENURUNAN) KAS |   | =D18+D24+D30 |
| 33 | Kas Awal Periode |   | =formula |
| 34 | KAS AKHIR PERIODE |   | =D32+D33 |
| 36 | Check (vs Neraca) |   | =D34 - '6_NERACA'!D10 |

> Formula spesifik tiap baris ada di Dokumen 04 §AK.

---

## 9. Sheet `8_CALK`

### 9.1 Struktur Sheet

```
Row 2   : Judul "CATATAN ATAS LAPORAN KEUANGAN"
Row 3   : =nrEntitas & " — Periode " & ...
Row 5+  : Section per CALK-#
```

### 9.2 Template per CALK

```
[CALK-1]  Pendapatan
─────────────────────────────────
Kebijakan: <teks naratif — diisi manual>

Rincian:
   Akun                 Periode Ini   Periode Lalu
   Penjualan Barang     =formula      =formula
   Pendapatan Jasa      =formula      =formula
   (Retur Penjualan)    =formula      =formula
   (Diskon Penjualan)   =formula      =formula
   ─────────────────────────────────
   TOTAL                =SUM          =SUM
```

> Detail formula & template naratif ada di **Dokumen 05 (CALK Automation)**.

---

## 10. Sheet `9_AUDIT_LOG`

| # | Kolom | Tipe | Diisi oleh |
|---|---|---|---|
| 1 | `Timestamp` | DateTime | VBA |
| 2 | `User` | Text | VBA |
| 3 | `Aksi` | Enum (INSERT/UPDATE/DELETE/POST/CLOSE) | VBA |
| 4 | `Sheet` | Text | VBA |
| 5 | `Range` | Text | VBA |
| 6 | `OldValue` | Text | VBA |
| 7 | `NewValue` | Text | VBA |
| 8 | `Voucher` | Text | VBA (jika ada) |

Tabel ini dibuat sebagai `tblAuditLog` (jangan di-protect penulisan oleh VBA, tapi di-protect dari user via `Worksheet.Protect UserInterfaceOnly:=True`).

---

## 11. Ringkasan Named Range Global

```
nrEntitas         → 10_PARAM!$B$2
nrNPWP            → 10_PARAM!$B$3
nrCurrency        → 10_PARAM!$B$4
nrPeriodeAwal     → 10_PARAM!$B$5
nrPeriodeAkhir    → 10_PARAM!$B$6
nrPembAwal        → 10_PARAM!$B$7
nrPembAkhir       → 10_PARAM!$B$8
nrTarifPajak      → 10_PARAM!$B$9
nrLastClosed      → 10_PARAM!$B$10
nrVersi           → 10_PARAM!$B$11
nrDefaultUser     → 10_PARAM!$B$12

nrKodeAkunAktif   → FILTER(tblCOA[Kode], (tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
nrNamaAkunAktif   → FILTER(tblCOA[Nama], (tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
nrAllKodeAkun     → tblCOA[Kode]
```

---

## 12. Aturan Proteksi Sheet

| Sheet | Protect? | Allow |
|---|---|---|
| 0_DASHBOARD | ✓ | klik tombol & dropdown |
| 1_COA | ✓ | edit hanya kolom non-formula |
| 2_JURNAL | ✓ | tambah baris (`AllowInsertRows`), edit input cells |
| 3_BUKU_BESAR | ✓ | dropdown C3, F3, I3 |
| 4_NERACA_SALDO | ✓ | view-only |
| 5_LABA_RUGI | ✓ | view-only |
| 6_NERACA | ✓ | view-only |
| 7_ARUS_KAS | ✓ | view-only |
| 8_CALK | ✓ | hanya cell narasi |
| 9_AUDIT_LOG | ✓ | UI-only (VBA tetap bisa write — `UserInterfaceOnly`) |
| 10_PARAM | ✓ | edit Periode, Tarif Pajak, dll. |

> Protect dengan password lemah `view` agar reviewer bisa unprotect saat audit.
