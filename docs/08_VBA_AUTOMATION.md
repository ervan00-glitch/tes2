# 08 — VBA Automation: Navigasi, Validasi, Auto-Posting, Audit Log

> Workbook ini bisa berjalan **tanpa VBA** menggunakan formula saja. Tapi
> beberapa hal **hanya mungkin via VBA**: audit log timestamp, anti-backdate,
> tombol shape (bukan hyperlink), auto-posting jurnal repetitif, dan locking sheet.
> Dokumen ini menjelaskan **apa yang ada** di setiap modul VBA & cara kerjanya.
>
> Source code lengkap ada di folder [`/vba`](../vba). Tinggal import.

---

## 1. Daftar Modul VBA

| File | Tipe | Fungsi |
|---|---|---|
| `Module_Navigation.bas` | Module | Subroutine `goSheet`, `goDashboard`, `goJurnal`, dll. |
| `Module_Validation.bas` | Module | Validasi balance jurnal, voucher, periode tutup |
| `Module_AutoPosting.bas` | Module | Posting otomatis jurnal repetitif (gaji, penyusutan) |
| `Module_AuditLog.bas` | Module | Tulis log perubahan ke sheet `9_AUDIT_LOG` |
| `Module_PeriodMgmt.bas` | Module | Tutup buku, snapshot, roll-forward |
| `ThisWorkbook.cls` | Class | Event Workbook_Open, BeforeSave, BeforeClose |
| `Sheet_JurnalUmum.cls` | Class | Event Worksheet_Change di Jurnal (audit log + validasi) |
| `Sheet_Dashboard.cls` | Class | Event Worksheet_Change untuk slicer periode |

---

## 2. Cara Import VBA ke Workbook

1. Tekan `Alt + F11` untuk buka VBA editor.
2. `File > Import File` → pilih satu per satu file `.bas` & `.cls` dari folder `vba/`.
3. Untuk file `.cls` yang menempel ke sheet (misal `Sheet_JurnalUmum.cls`):
   - Buka kode-behind sheet (double-click sheet di Project Explorer).
   - Salin isi `Sheet_JurnalUmum.cls` (kecuali baris `BEGIN/END` di awal/akhir) ke sana.
   - Atau import lalu pindahkan kode manual.
4. Untuk `ThisWorkbook.cls`: buka `ThisWorkbook` di Project Explorer, paste isinya.
5. Save sebagai `.xlsm` (Macro-Enabled).
6. Saat buka workbook → klik **Enable Content** (Trust Center bar).

---

## 3. Modul Navigasi (`Module_Navigation.bas`)

### 3.1 Konsep

Setiap shape/button di workbook dapat di-`Assign Macro` ke salah satu sub berikut.
Lebih maintainable daripada `HYPERLINK` karena:
- Bisa pakai shape custom (rounded rect dengan icon).
- Bisa dimatikan tombol untuk user tertentu.
- Bisa log "siapa pindah ke mana".

### 3.2 Public Subroutines

```vba
Public Sub goDashboard()
Public Sub goCOA()
Public Sub goJurnal()
Public Sub goBukuBesar()
Public Sub goNeracaSaldo()
Public Sub goLabaRugi()
Public Sub goNeraca()
Public Sub goArusKas()
Public Sub goCALK()
Public Sub goAuditLog()
Public Sub goParam()
```

Semua memanggil helper:
```vba
Private Sub NavigateTo(sheetName As String, Optional cell As String = "A1")
    On Error Resume Next
    Application.ScreenUpdating = False
    Sheets(sheetName).Visible = xlSheetVisible
    Sheets(sheetName).Activate
    Sheets(sheetName).Range(cell).Select
    Application.ScreenUpdating = True
    LogNavigation sheetName    ' opsional: catat di audit log
End Sub
```

### 3.3 Cara Pasang Tombol di Dashboard

1. `Insert > Shape > Rounded Rectangle`.
2. Style: fill navy-700, no outline, drop shadow.
3. Tambah teks: "▸ Jurnal Umum".
4. Klik kanan → **Assign Macro** → pilih `goJurnal`.

---

## 4. Modul Validasi (`Module_Validation.bas`)

### 4.1 Validasi Voucher Balance

```vba
Public Function IsVoucherBalanced(noBukti As String) As Boolean
    Dim tbl As ListObject
    Set tbl = Sheets("2_JURNAL_UMUM").ListObjects("tblJurnal")

    Dim totDr As Double, totCr As Double
    totDr = Application.SumIfs(tbl.ListColumns("Debit").DataBodyRange, _
                               tbl.ListColumns("NoBukti").DataBodyRange, noBukti)
    totCr = Application.SumIfs(tbl.ListColumns("Kredit").DataBodyRange, _
                               tbl.ListColumns("NoBukti").DataBodyRange, noBukti)

    IsVoucherBalanced = (Round(totDr - totCr, 2) = 0)
End Function
```

### 4.2 Cek Sebelum Save

```vba
Public Function PreSaveCheck() As Boolean
    Dim totDr As Double, totCr As Double
    totDr = Application.WorksheetFunction.Sum( _
        Sheets("2_JURNAL_UMUM").ListObjects("tblJurnal").ListColumns("Debit").DataBodyRange)
    totCr = Application.WorksheetFunction.Sum( _
        Sheets("2_JURNAL_UMUM").ListObjects("tblJurnal").ListColumns("Kredit").DataBodyRange)

    If Round(totDr - totCr, 2) <> 0 Then
        Dim ans As VbMsgBoxResult
        ans = MsgBox("Jurnal tidak balance (selisih: " & Format(totDr - totCr, "#,##0") & _
                     "). Tetap simpan?", vbExclamation + vbYesNo, "Pre-Save Check")
        PreSaveCheck = (ans = vbYes)
    Else
        PreSaveCheck = True
    End If
End Function
```

Dipanggil dari `ThisWorkbook.Workbook_BeforeSave`.

### 4.3 Validasi Akun Aktif

```vba
Public Function IsAccountActive(kode As String) As Boolean
    On Error Resume Next
    Dim tbl As ListObject
    Set tbl = Sheets("1_COA").ListObjects("tblCOA")

    Dim m As Variant
    m = Application.Match(kode, tbl.ListColumns("Kode").DataBodyRange, 0)
    If IsError(m) Then
        IsAccountActive = False
        Exit Function
    End If

    Dim row As ListRow
    Set row = tbl.ListRows(CLng(m))
    IsAccountActive = (row.Range.Cells(1, 14).Value = True And _
                       row.Range.Cells(1, 7).Value = False)  ' Aktif=TRUE & IsHeader=FALSE
End Function
```

---

## 5. Modul Auto-Posting (`Module_AutoPosting.bas`)

### 5.1 Use Case

Beberapa jurnal diulang setiap bulan dengan pola yang sama:
- Jurnal penyusutan aset tetap.
- Jurnal amortisasi.
- Jurnal gaji & BPJS (template).
- Jurnal akrual sewa, listrik.

### 5.2 Pendekatan Template

Buat sheet `_TEMPLATE_JURNAL` (hidden) dengan baris-baris template:

| Kategori | Tanggal Pattern | NoBukti Pattern | Keterangan | KodeAkun | Debit | Kredit | Frequency |
|---|---|---|---|---|---|---|---|
| PENYUSUTAN | EOMONTH | DEP-{YYYYMM} | Penyusutan Bangunan | 6207 | 5000 | 0 | Monthly |
| PENYUSUSTAN | EOMONTH | DEP-{YYYYMM} | Akm Peny Bangunan | 1211 | 0 | 5000 | Monthly |
| GAJI | 25 | GAJI-{YYYYMM} | Beban Gaji | 6201 | 30000 | 0 | Monthly |
| ... | ... | ... | ... | ... | ... | ... | ... |

### 5.3 Subroutine `PostingDepresiasi`

```vba
Public Sub PostingDepresiasi()
    Dim ws As Worksheet
    Set ws = Sheets("2_JURNAL_UMUM")

    Dim tbl As ListObject
    Set tbl = ws.ListObjects("tblJurnal")

    Dim periode As Date
    periode = Application.WorksheetFunction.EoMonth(Range("nrPeriodeAwal").Value, 0)
    Dim noBukti As String
    noBukti = "DEP-" & Format(periode, "yyyymm")

    ' Cek duplikasi
    If Not IsError(Application.Match(noBukti, tbl.ListColumns("NoBukti").DataBodyRange, 0)) Then
        MsgBox "Posting depresiasi periode " & Format(periode, "mmm-yyyy") & _
               " sudah pernah dilakukan.", vbExclamation
        Exit Sub
    End If

    ' Ambil template depresiasi
    Dim tmpl As ListObject
    Set tmpl = Sheets("_TEMPLATE_JURNAL").ListObjects("tblTemplate")

    Dim row As ListRow
    For Each row In tmpl.ListRows
        If row.Range.Cells(1, 1).Value = "PENYUSUTAN" Then
            Dim newRow As ListRow
            Set newRow = tbl.ListRows.Add
            newRow.Range.Cells(1, 1).Value = periode               ' Tanggal
            newRow.Range.Cells(1, 2).Value = noBukti               ' NoBukti
            newRow.Range.Cells(1, 3).Value = row.Range.Cells(1, 4) ' Keterangan
            newRow.Range.Cells(1, 4).Value = row.Range.Cells(1, 5) ' KodeAkun
            newRow.Range.Cells(1, 6).Value = row.Range.Cells(1, 6) ' Debit
            newRow.Range.Cells(1, 7).Value = row.Range.Cells(1, 7) ' Kredit
            newRow.Range.Cells(1, 8).Value = "AUTO-POST"            ' Ref
            newRow.Range.Cells(1, 9).Value = Application.UserName  ' User
            newRow.Range.Cells(1, 10).Value = Now()                ' Timestamp
            newRow.Range.Cells(1, 11).Value = "Posted"             ' Status
        End If
    Next row

    LogAudit "POST", "2_JURNAL_UMUM", noBukti, "", "Auto-posting depresiasi"

    MsgBox "Posting depresiasi " & noBukti & " berhasil.", vbInformation
End Sub
```

### 5.4 Subroutine Generik `PostingFromTemplate(kategori)`

```vba
Public Sub PostingFromTemplate(kategori As String, _
                                Optional voucherPrefix As String = "")
    ' Generic version of PostingDepresiasi — bisa dipakai untuk
    ' "GAJI", "AKRUAL", "AMORTISASI", dll.
    ' (lihat source code lengkap di vba/Module_AutoPosting.bas)
End Sub
```

### 5.5 Reverse Posting

Kadang user salah posting. Tambah subroutine:

```vba
Public Sub ReversePosting(noBukti As String)
    Dim tbl As ListObject
    Set tbl = Sheets("2_JURNAL_UMUM").ListObjects("tblJurnal")

    Dim i As Long
    For i = tbl.ListRows.Count To 1 Step -1
        If tbl.ListRows(i).Range.Cells(1, 2).Value = noBukti Then
            ' Tambah baris balikan (Dr↔Cr)
            Dim src As Range
            Set src = tbl.ListRows(i).Range
            Dim newRow As ListRow
            Set newRow = tbl.ListRows.Add
            newRow.Range.Cells(1, 1).Value = src.Cells(1, 1).Value     ' Tanggal
            newRow.Range.Cells(1, 2).Value = noBukti & "-REV"
            newRow.Range.Cells(1, 3).Value = "REVERSAL: " & src.Cells(1, 3).Value
            newRow.Range.Cells(1, 4).Value = src.Cells(1, 4).Value
            newRow.Range.Cells(1, 6).Value = src.Cells(1, 7).Value     ' Dr ← Cr
            newRow.Range.Cells(1, 7).Value = src.Cells(1, 6).Value     ' Cr ← Dr
            newRow.Range.Cells(1, 8).Value = "REVERSAL"
            newRow.Range.Cells(1, 9).Value = Application.UserName
            newRow.Range.Cells(1, 10).Value = Now()
            newRow.Range.Cells(1, 11).Value = "Reversed"
        End If
    Next i

    LogAudit "REVERSE", "2_JURNAL_UMUM", noBukti, "", "Reversal voucher"
End Sub
```

---

## 6. Modul Audit Log (`Module_AuditLog.bas`)

### 6.1 Public Subroutine

```vba
Public Sub LogAudit(aksi As String, sheetName As String, _
                    rng As String, oldVal As Variant, newVal As Variant, _
                    Optional voucher As String = "")
    Dim ws As Worksheet
    Set ws = Sheets("9_AUDIT_LOG")

    ' Sheet protect bypass — UserInterfaceOnly memungkinkan VBA tulis tanpa unprotect
    ws.Protect Password:="audit", UserInterfaceOnly:=True

    Dim tbl As ListObject
    Set tbl = ws.ListObjects("tblAuditLog")

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add

    newRow.Range.Cells(1, 1).Value = Now()
    newRow.Range.Cells(1, 2).Value = Application.UserName
    newRow.Range.Cells(1, 3).Value = aksi
    newRow.Range.Cells(1, 4).Value = sheetName
    newRow.Range.Cells(1, 5).Value = rng
    newRow.Range.Cells(1, 6).Value = CStr(oldVal)
    newRow.Range.Cells(1, 7).Value = CStr(newVal)
    newRow.Range.Cells(1, 8).Value = voucher
End Sub
```

### 6.2 Trigger via `Sheet_JurnalUmum.cls`

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo Cleanup

    Application.EnableEvents = False

    Dim cell As Range
    For Each cell In Target
        ' Skip jika di luar tblJurnal
        Dim tbl As ListObject
        Set tbl = Me.ListObjects("tblJurnal")
        If Intersect(cell, tbl.DataBodyRange) Is Nothing Then GoTo NextCell

        ' Anti-backdate
        Dim lastClosed As Date
        lastClosed = ThisWorkbook.Names("nrLastClosed").RefersToRange.Value
        Dim rowDate As Variant
        rowDate = Me.Cells(cell.Row, tbl.ListColumns("Tanggal").Index + tbl.HeaderRowRange.Column - 1).Value
        If IsDate(rowDate) Then
            If CDate(rowDate) <= lastClosed And lastClosed > 0 Then
                Application.Undo
                MsgBox "Periode " & Format(rowDate, "mmm-yyyy") & _
                       " sudah ditutup. Edit tidak diperbolehkan.", vbExclamation
                GoTo Cleanup
            End If
        End If

        ' Auto-fill metadata jika baris baru
        Dim r As Long: r = cell.Row
        If Me.Cells(r, tbl.ListColumns("User").Index + tbl.HeaderRowRange.Column - 1).Value = "" Then
            Me.Cells(r, tbl.ListColumns("User").Index + tbl.HeaderRowRange.Column - 1).Value = Application.UserName
            Me.Cells(r, tbl.ListColumns("Timestamp").Index + tbl.HeaderRowRange.Column - 1).Value = Now()
        End If

        ' Log perubahan
        LogAudit "UPDATE", Me.Name, cell.Address, "", cell.Value

NextCell:
    Next cell

Cleanup:
    Application.EnableEvents = True
End Sub
```

### 6.3 Snapshot Sebelum Edit (Old Value)

Tantangan: `Worksheet_Change` hanya dapat **new value**. Untuk old value:

```vba
Private oldValues As Object  ' Dictionary

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    If oldValues Is Nothing Then Set oldValues = CreateObject("Scripting.Dictionary")
    oldValues.RemoveAll
    Dim c As Range
    For Each c In Target
        oldValues(c.Address) = c.Value
    Next c
End Sub
```

Lalu di `Worksheet_Change`, kita bisa baca `oldValues(cell.Address)`.

---

## 7. Modul Period Management (`Module_PeriodMgmt.bas`)

### 7.1 Tutup Buku

```vba
Public Sub TutupBuku()
    Dim periodEnd As Date
    periodEnd = Range("nrPeriodeAkhir").Value

    If MsgBox("Tutup buku per " & Format(periodEnd, "dd-mmm-yyyy") & "?" & vbCrLf & _
              "Setelah ditutup, transaksi periode ini tidak bisa diubah.", _
              vbQuestion + vbYesNo) = vbNo Then Exit Sub

    ' Pastikan check passed
    If Sheets("_CHECK").Range("B11").Value <> "● ALL CHECKS PASSED" Then
        MsgBox "Beberapa sanity check gagal. Periksa _CHECK terlebih dahulu.", vbCritical
        Exit Sub
    End If

    Range("nrLastClosed").Value = periodEnd

    ' Tandai semua jurnal periode ini sebagai 'Closed'
    Dim tbl As ListObject
    Set tbl = Sheets("2_JURNAL_UMUM").ListObjects("tblJurnal")
    Dim row As ListRow
    For Each row In tbl.ListRows
        Dim t As Variant: t = row.Range.Cells(1, 1).Value
        If IsDate(t) And CDate(t) <= periodEnd Then
            row.Range.Cells(1, 11).Value = "Closed"
        End If
    Next row

    LogAudit "CLOSE", "Workbook", "", "", "Tutup buku per " & Format(periodEnd, "dd-mmm-yyyy")
    MsgBox "Buku berhasil ditutup.", vbInformation
End Sub
```

### 7.2 Buka Periode Baru

```vba
Public Sub BukaPeriodeBaru()
    Dim lastClosed As Date
    lastClosed = Range("nrLastClosed").Value
    If lastClosed = 0 Then
        MsgBox "Belum ada periode yang ditutup.", vbExclamation
        Exit Sub
    End If

    Dim newStart As Date, newEnd As Date
    newStart = lastClosed + 1
    newEnd = Application.WorksheetFunction.EoMonth(newStart, 0)

    Range("nrPeriodeAwal").Value = newStart
    Range("nrPeriodeAkhir").Value = newEnd

    ' Auto-set periode pembanding (bulan sebelumnya)
    Range("nrPembAwal").Value = DateSerial(Year(lastClosed), Month(lastClosed), 1)
    Range("nrPembAkhir").Value = lastClosed

    LogAudit "OPEN", "Workbook", "", "", _
             "Buka periode " & Format(newStart, "mmm-yyyy")

    MsgBox "Periode " & Format(newStart, "mmm-yyyy") & " dibuka.", vbInformation
End Sub
```

### 7.3 Snapshot

Sudah ada di Dok. 06 §3.2.

---

## 8. Workbook Events (`ThisWorkbook.cls`)

```vba
Private Sub Workbook_Open()
    ' Aktifkan dashboard saat dibuka
    On Error Resume Next
    Sheets("0_DASHBOARD").Activate
    Range("A1").Select

    ' Inisialisasi proteksi sheet (jika belum)
    Dim ws As Worksheet
    For Each ws In Worksheets
        ws.Protect Password:="view", UserInterfaceOnly:=True, _
                   AllowFiltering:=True, AllowSorting:=True
    Next ws

    ' Set tampilan
    Application.DisplayFormulaBar = False
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    If Not PreSaveCheck() Then
        Cancel = True
        MsgBox "Save dibatalkan. Perbaiki masalah balance terlebih dahulu.", vbExclamation
    End If
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Application.DisplayFormulaBar = True
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayHeadings = True
End Sub
```

---

## 9. Performance Considerations

VBA bisa lambat di workbook besar. Praktik baik:

```vba
Sub FastOperation()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayStatusBar = False

    ' ... (kode utama) ...

    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.DisplayStatusBar = True
End Sub
```

Selalu set `EnableEvents = False` di tengah `Worksheet_Change` agar **tidak rekursif**.

---

## 10. Security & Distribution

1. **Code-sign macro**: gunakan `SelfCert.exe` (gratis dari Office) agar trust prompt hilang.
2. **VBA Project Password**: di VBE → `Tools > VBAProject Properties > Protection`. Set password agar source tidak bisa dilihat (catatan: bukan keamanan kuat).
3. **File password**: `File > Info > Protect Workbook > Encrypt with Password`.
4. **Trust Center setting**: untuk perusahaan, deploy via Group Policy yang trust folder tertentu.

---

## 11. Daftar Macro yang Bisa Di-trigger via Tombol

Letakkan tombol-tombol ini di Dashboard atau ribbon custom:

| Macro | Lokasi Tombol | Warna | Icon |
|---|---|---|---|
| `goJurnal` | Dashboard | navy-700 | book |
| `goLabaRugi` | Dashboard | navy-700 | chart |
| `TutupBuku` | Dashboard | red-600 | lock |
| `BukaPeriodeBaru` | Dashboard | green-600 | calendar |
| `MakeSnapshot` | Dashboard | gray-500 | camera |
| `PostingDepresiasi` | Param sheet | amber-500 | refresh |
| `RollForwardSaldoAwal` | Param sheet | navy-700 | forward |
| `ReversePosting` | Jurnal | red-600 | undo |

---

## 12. Custom Ribbon (Bonus)

Untuk pengalaman seperti ERP, buat ribbon tab "Akuntansi" via **Office RibbonX Editor**.

XML file (`customUI14.xml`):

```xml
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabAkun" label="Akuntansi" insertAfterMso="TabHome">
        <group id="grpNav" label="Navigasi">
          <button id="bDash" label="Dashboard" imageMso="Home" size="large" onAction="goDashboard"/>
          <button id="bJur" label="Jurnal"   imageMso="ListMacroNamesGallery" size="large" onAction="goJurnal"/>
          <button id="bLR"  label="Laba Rugi" imageMso="ChartTypeLine" size="large" onAction="goLabaRugi"/>
          <button id="bNR"  label="Neraca"   imageMso="TableProperties" size="large" onAction="goNeraca"/>
        </group>
        <group id="grpAct" label="Aksi">
          <button id="bClose" label="Tutup Buku" imageMso="Lock" size="large" onAction="TutupBuku"/>
          <button id="bOpen"  label="Buka Periode" imageMso="DateAndTimePickerInsert" size="large" onAction="BukaPeriodeBaru"/>
          <button id="bSnap"  label="Snapshot" imageMso="ScreenshotInsert" size="large" onAction="MakeSnapshot"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
```

Tutorial detail: cari "Office RibbonX Editor github".

---

## 13. Daftar File VBA yang Akan Dibuat

Berkas siap import ada di folder [`/vba`](../vba):

- `Module_Navigation.bas`
- `Module_Validation.bas`
- `Module_AutoPosting.bas`
- `Module_AuditLog.bas`
- `Module_PeriodMgmt.bas`
- `ThisWorkbook.cls`
- `Sheet_JurnalUmum.cls`
- `Sheet_Dashboard.cls`

(File ini akan ditulis di task #11 — sementara dokumen ini menyajikan **konsep** & cuplikan kode kunci.)
