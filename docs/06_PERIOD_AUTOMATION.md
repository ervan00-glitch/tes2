# 06 — Otomatisasi Periode Bulanan & Roll-Forward

> Periode adalah konsep paling rumit di akuntansi spreadsheet: setiap bulan
> Anda perlu (1) **menutup buku** lama, (2) **membawa saldo** ke bulan baru, dan
> (3) **mempertahankan histori** untuk komparasi. Dokumen ini memberi 3 strategi
> dengan trade-off berbeda — pilih sesuai kebutuhan.

---

## 1. Strategi Periode (3 Opsi)

| Strategi | Jurnal | Saldo Awal | Histori | Risiko | Cocok untuk |
|---|---|---|---|---|---|
| **A — Single-Workbook (rolling)** | 1 sheet, terus bertambah | dihitung dari `Tanggal<nrPeriodeAwal` | otomatis (data utuh) | file membengkak | UMKM, ≤ 3 tahun data |
| **B — Snapshot per Periode** | 1 sheet, di-archive di-akhir bulan | hard-copy dari snapshot | dikunci di snapshot sheet | manual lebih banyak | perusahaan menengah, audit ketat |
| **C — Multi-Workbook + Linking** | tiap bulan = 1 file | link ke saldo akhir bulan lalu | distribusi (per file) | dependency rapuh | grup perusahaan, distributed teams |

> Rekomendasi default: **Strategi A** + ekspor PDF setiap akhir bulan untuk arsip audit.

---

## 2. Strategi A — Rolling Single-Workbook (Direkomendasikan)

### 2.1 Konsep

- **Satu sheet `tblJurnal`** dipakai selamanya.
- Filter periode dilakukan via `nrPeriodeAwal` & `nrPeriodeAkhir`.
- "Saldo Awal" untuk periode tertentu = `tblCOA[SaldoAwalDr/Cr]` ditambah seluruh mutasi sebelum periode.
- "Tutup buku" hanya secara *logical* — set `nrLastClosed` di `10_PARAM`.

### 2.2 Cara Mengganti Periode (Workflow Bulanan)

User flow saat ganti dari Mei ke Juni:

```
1. Buka workbook
2. Sheet 10_PARAM:
     nrPeriodeAwal     → 2026-06-01
     nrPeriodeAkhir    → 2026-06-30
     nrPembAwal        → 2026-05-01
     nrPembAkhir       → 2026-05-31
     nrLastClosed      → 2026-05-31
3. Semua sheet laporan otomatis re-calculate.
4. Klik tombol [TUTUP BUKU] (VBA, opsional) → sheet jurnal di-protect untuk Tanggal ≤ nrLastClosed.
```

### 2.3 Saldo Awal Otomatis

Saldo awal periode mana pun = **opening balance entitas + akumulasi mutasi sebelum periode**.

LAMBDA helper:
```excel
Name : _OpeningBalance
Refers to:
=LAMBDA(prefix, periodeMulai,
   _BalanceByPrefix(prefix, periodeMulai-1)
)
```

Cell `D33` di sheet Arus Kas:
```excel
=_OpeningBalance("110", nrPeriodeAwal)
```

> `periodeMulai-1` artinya "akhir hari sebelum periode dimulai" — menjamin saldo
> awal mencakup *semua* transaksi historis.

### 2.4 Aturan Edit Setelah Tutup Buku

Setelah `nrLastClosed` di-set, transaksi dengan `Tanggal ≤ nrLastClosed` tidak boleh diubah/dihapus.

Implementasi via **Conditional Formatting + Worksheet_Change** (VBA):

```vba
' Di Sheet_JurnalUmum (cls)
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim lastClosed As Date
    lastClosed = ThisWorkbook.Names("nrLastClosed").RefersToRange.Value
    If lastClosed = 0 Then Exit Sub

    Dim cell As Range
    For Each cell In Target
        Dim rowDate As Variant
        rowDate = Me.Cells(cell.Row, "B").Value  ' kolom Tanggal
        If IsDate(rowDate) Then
            If CDate(rowDate) <= lastClosed Then
                Application.EnableEvents = False
                Application.Undo
                MsgBox "Periode " & Format(rowDate, "mmm-yyyy") & _
                       " sudah ditutup. Edit tidak diperbolehkan.", vbExclamation
                Application.EnableEvents = True
                Exit Sub
            End If
        End If
    Next
End Sub
```

> Override hanya bila pengguna unprotect dengan password admin (lihat dok. 08).

### 2.5 Year-End Closing (Tahun Buku Baru)

Setiap akhir tahun:

1. Pastikan Laba Rugi periode 12 bulan sudah final.
2. Buat **closing entry**:
   ```
   Dr. 4101 Penjualan ............ 12,000,000
   Dr. ...
       Cr. 5101 HPP ........... 6,000,000
       Cr. 6201 Beban Gaji .... 2,000,000
       Cr. ...
       Cr. 3104 Laba Tahun Berjalan ... 4,000,000
   ```
3. Lalu transfer ke saldo laba ditahan:
   ```
   Dr. 3104 Laba Tahun Berjalan ... 4,000,000
       Cr. 3103 Saldo Laba Ditahan ... 4,000,000
   ```
4. Update `tblCOA[SaldoAwalDr/Cr]` untuk semua akun Neraca berdasarkan saldo akhir 31 Des.
5. Hapus / arsipkan transaksi tahun lama (atau pertahankan jika storage cukup).
6. Set `nrPeriodeAwal/Akhir` ke periode tahun baru.

> Disarankan: **export PDF semua laporan** sebelum melakukan closing tahunan.

---

## 3. Strategi B — Snapshot per Periode

### 3.1 Konsep

Setiap akhir bulan, sebuah sheet snapshot dibuat:
- `SNAP_2026_05_NS` — snapshot Neraca Saldo Mei
- `SNAP_2026_05_LR` — snapshot Laba Rugi Mei
- `SNAP_2026_05_NR` — snapshot Neraca Mei

Snapshot = **paste values** dari sheet aktif. Setelah dibuat, dia **immutable**.

### 3.2 VBA Snapshot

```vba
Sub MakeSnapshot()
    Dim periodLabel As String
    periodLabel = Format(Range("nrPeriodeAkhir"), "yyyy_mm")

    Dim sourceSheets As Variant
    sourceSheets = Array("4_NERACA_SALDO", "5_LABA_RUGI", "6_NERACA", "7_ARUS_KAS")

    Dim s As Variant
    For Each s In sourceSheets
        Dim newName As String
        newName = "SNAP_" & periodLabel & "_" & Right(s, Len(s) - 2)

        Sheets(s).Copy After:=Sheets(Sheets.Count)
        Dim newSheet As Worksheet
        Set newSheet = ActiveSheet
        newSheet.Name = newName

        ' Convert formula → values
        newSheet.UsedRange.Copy
        newSheet.UsedRange.PasteSpecial xlPasteValues
        newSheet.Tab.Color = RGB(150, 150, 150)
        newSheet.Visible = xlSheetVeryHidden  ' hidden, hanya VBA bisa unhide
    Next s

    Application.CutCopyMode = False
    MsgBox "Snapshot " & periodLabel & " berhasil dibuat.", vbInformation
End Sub
```

### 3.3 Manfaat

- Reproducible: laporan bulan Mei selalu sama bahkan jika Anda men-edit Jurnal di bulan Juni.
- Audit-friendly: auditor selalu mendapat angka yang sama saat me-review.
- Aman dari "lupa data".

### 3.4 Kekurangan

- File membengkak.
- Tidak otomatis ter-update jika ada koreksi backdate (memang ini aturannya).

---

## 4. Strategi C — Multi-Workbook

### 4.1 Konsep

Setiap bulan = 1 file `.xlsx`:
- `Akuntansi_2026_05.xlsm`
- `Akuntansi_2026_06.xlsm`

Saldo awal di file Juni di-link via formula eksternal:
```excel
='C:\...\Akuntansi_2026_05.xlsm'!nrSaldoAkhirNeraca
```

Atau lebih aman: **paste values** saat memulai bulan baru.

### 4.2 Kapan Cocok

- Tim distributed (1 cabang = 1 file).
- Konsolidasi via Power Query (lihat dok. 09).

### 4.3 Risiko

- Path link bisa rusak saat file dipindah.
- Versioning manual.

---

## 5. Periode Comparative — Otomatis

Setiap laporan punya **2 kolom**: Periode Ini & Periode Lalu.
"Periode Lalu" dikontrol oleh `nrPembAwal` & `nrPembAkhir` di `10_PARAM`.

### 5.1 Auto-set "Periode Lalu" = Bulan Sebelumnya

Letakkan formula di B7 dan B8 sheet `10_PARAM` (atau gunakan VBA saat user ubah B5):

```excel
B7 (nrPembAwal):    =EOMONTH(nrPeriodeAwal, -1) - DAY(EOMONTH(nrPeriodeAwal, -1)) + 1
B8 (nrPembAkhir):   =EOMONTH(nrPeriodeAwal, -1)
```

Penjelasan:
- `EOMONTH(nrPeriodeAwal, -1)` = akhir bulan sebelum periode aktif.
- `... - DAY(...) + 1` = awal bulan sebelumnya.

### 5.2 Auto-set "Periode Lalu" = YTD vs YoY (Variant)

Untuk perusahaan yang ingin compare ke tahun lalu (bukan bulan lalu):

```excel
B7 (nrPembAwal):    =DATE(YEAR(nrPeriodeAwal)-1, MONTH(nrPeriodeAwal), 1)
B8 (nrPembAkhir):   =EOMONTH(B7, 0)
```

### 5.3 Dropdown "Mode Komparasi" (UX bonus)

Di Dashboard, beri dropdown `MoM / YoY / Custom` di cell mis. `K4`. Lalu di
`10_PARAM!B7,B8` gunakan IF:

```excel
B7: =IF('0_DASHBOARD'!K4="YoY",
        DATE(YEAR(nrPeriodeAwal)-1, MONTH(nrPeriodeAwal), 1),
        IF('0_DASHBOARD'!K4="MoM",
           EOMONTH(nrPeriodeAwal,-1) - DAY(EOMONTH(nrPeriodeAwal,-1)) + 1,
           B7))   ' Custom = nilai manual
```

---

## 6. Roll-Forward Saldo Awal

### 6.1 Tanpa VBA (Rolling Strategy A)

Saldo awal **selalu dihitung** dari `tblCOA` + akumulasi jurnal sebelum periode.
Tidak perlu roll-forward manual. Cukup ganti `nrPeriodeAwal/Akhir`.

### 6.2 Dengan VBA (Snapshot Strategy B)

```vba
Sub RollForwardSaldoAwal()
    ' Update tblCOA[SaldoAwalDr/Cr] berdasarkan saldo akhir periode aktif
    Dim wsCOA As Worksheet
    Set wsCOA = Sheets("1_COA")

    Dim tbl As ListObject
    Set tbl = wsCOA.ListObjects("tblCOA")

    Dim row As ListRow
    For Each row In tbl.ListRows
        Dim kode As String
        kode = row.Range.Cells(1, 1).Value
        If Len(kode) = 4 Then  ' hanya akun Level 4
            Dim posisi As String
            posisi = row.Range.Cells(1, 6).Value  ' kolom Posisi

            Dim saldoNet As Double
            saldoNet = Application.WorksheetFunction.Sum( _
                Sheets("4_NERACA_SALDO").Range("J:K"))  ' simplified

            ' (Versi lengkap: ambil saldo akhir per akun via INDEX/MATCH ke NS)
            Dim saldoAkun As Double
            saldoAkun = GetSaldoAkhir(kode)  ' helper function

            If posisi = "Debit" Then
                row.Range.Cells(1, 12).Value = Application.Max(saldoAkun, 0)  ' SaldoAwalDr
                row.Range.Cells(1, 13).Value = Application.Max(-saldoAkun, 0) ' SaldoAwalCr
            Else
                row.Range.Cells(1, 12).Value = Application.Max(-saldoAkun, 0)
                row.Range.Cells(1, 13).Value = Application.Max(saldoAkun, 0)
            End If
        End If
    Next row

    MsgBox "Roll-forward saldo awal berhasil.", vbInformation
End Sub

Function GetSaldoAkhir(kode As String) As Double
    Dim ns As Worksheet: Set ns = Sheets("4_NERACA_SALDO")
    Dim r As Long, lastRow As Long
    lastRow = ns.Cells(ns.Rows.Count, "B").End(xlUp).Row
    For r = 8 To lastRow
        If CStr(ns.Cells(r, "B").Value) = kode Then
            GetSaldoAkhir = ns.Cells(r, "J").Value - ns.Cells(r, "K").Value
            Exit Function
        End If
    Next r
End Function
```

> Jalankan setelah snapshot dibuat & sebelum mulai periode baru.

---

## 7. Anti-Backdate Protection

Setelah periode ditutup, jangan biarkan user menambah jurnal tanggal lama.

### 7.1 Data Validation di kolom Tanggal `tblJurnal`

```excel
=AND([@Tanggal] >= nrLastClosed + 1, [@Tanggal] <= nrPeriodeAkhir + 31)
```

Pesan error: *"Tanggal harus setelah periode terakhir yang ditutup."*

### 7.2 VBA Hard Block (lebih aman)

Lihat code di §2.4.

### 7.3 Override (Adjusting Entry)

Kadang auditor menemukan koreksi tahun lalu. Solusi:
- **Buat akun khusus**: `3104b — Penyesuaian Periode Lalu`.
- Posting koreksi di periode aktif dengan akun ini → tidak mengubah saldo Laba Rugi historis.
- Disclose di CALK-15 sebagai *prior period adjustment*.

---

## 8. Periode Mid-Year (Interim Reporting)

Bagi yang butuh laporan kuartalan / semester:

```
Q1: nrPeriodeAwal=Jan-1, nrPeriodeAkhir=Mar-31, Pemb: Jan-Mar tahun lalu
Q2: nrPeriodeAwal=Apr-1, nrPeriodeAkhir=Jun-30, ...
```

Semua formula di Dok. 04 & 05 sudah otomatis menyesuaikan — cukup ganti tanggal.

---

## 9. Multi-Periode Comparison Dashboard (Bonus)

Buat sheet bantu `_PeriodLog` (hidden) yang menyimpan saldo akhir per akun untuk
12 bulan terakhir. Dipakai untuk chart tren dashboard.

```excel
' Header: Bulan | Total Aset | Total Liab | Total Ekuitas | Pendapatan | Laba Bersih

A2: =EOMONTH(nrPeriodeAkhir, -11)
A3: =EOMONTH(A2, 1)
... drag sampai A13

B2: =_BalanceByPrefix("1", A2)
C2: =_BalanceByPrefix("2", A2)
D2: =_BalanceByPrefix("3", A2)
E2: =SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], "4*", tblJurnal[Tanggal], "<="&A2)
   -SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], "4*", tblJurnal[Tanggal], "<="&A2)
F2: =E2 - (sum beban kumulatif)
```

Hasil tabel `_PeriodLog` dipakai chart line di Dashboard.

> Performa: kalau data > 5 tahun, ganti formula → Power Query (dok. 09) untuk hitung sekali per refresh.

---

## 10. Checklist Tutup Buku Bulanan (SOP)

Buat sebagai sheet `Z_SOP_TUTUP_BUKU` atau dokumen wajib di awal bulan:

- [ ] **Pre-close**: pastikan semua jurnal bulan ini sudah masuk.
- [ ] Periksa `_CHECK!B11` = "● ALL CHECKS PASSED".
- [ ] Periksa setiap voucher balance (CF kuning sudah hilang).
- [ ] Cek Buku Besar untuk akun-akun kunci (Kas, Bank, Piutang, Hutang, Persediaan).
- [ ] Lakukan rekonsiliasi bank (di luar workbook).
- [ ] Posting jurnal penyusutan, amortisasi, akrual.
- [ ] Posting jurnal pajak (PPh 21, PPh 25, PPN).
- [ ] **Close**: set `nrLastClosed` = akhir bulan.
- [ ] (Opsional) Klik tombol [Snapshot] untuk arsip immutable.
- [ ] Export PDF: LR, Neraca, AK, CALK ke folder `archive/2026/05/`.
- [ ] **Open new period**: ubah `nrPeriodeAwal/Akhir` ke bulan berikutnya.
- [ ] Verifikasi `nrPembAwal/Akhir` otomatis ter-update (atau set manual).
- [ ] Tinjau Dashboard — pastikan KPI muncul wajar.
