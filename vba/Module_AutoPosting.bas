Attribute VB_Name = "Module_AutoPosting"
'================================================================
' Module_AutoPosting
' Tujuan : Posting otomatis jurnal repetitif (penyusutan, gaji,
'          akrual) berdasarkan template di sheet _TEMPLATE_JURNAL.
'          Juga menyediakan fungsi Reverse Posting.
'================================================================
Option Explicit

Private Const SHEET_TEMPLATE As String = "_TEMPLATE_JURNAL"
Private Const TABLE_TEMPLATE As String = "tblTemplate"

'================================================================
' Posting otomatis berdasarkan kategori (PENYUSUTAN, AMORTISASI,
' GAJI, AKRUAL_SEWA, dst.) — sesuai kolom Kategori di template.
'================================================================
Public Sub PostingFromTemplate(ByVal kategori As String, _
                                Optional ByVal voucherPrefix As String = "")
    On Error GoTo Fail

    Dim wsTmpl As Worksheet
    On Error Resume Next
    Set wsTmpl = ThisWorkbook.Worksheets(SHEET_TEMPLATE)
    On Error GoTo Fail
    If wsTmpl Is Nothing Then
        MsgBox "Sheet template '" & SHEET_TEMPLATE & "' tidak ditemukan." & vbCrLf & _
               "Silakan buat sheet template terlebih dahulu.", vbExclamation
        Exit Sub
    End If

    Dim tmpl As ListObject
    Set tmpl = wsTmpl.ListObjects(TABLE_TEMPLATE)

    Dim tblJ As ListObject
    Set tblJ = ThisWorkbook.Worksheets("2_JURNAL_UMUM").ListObjects("tblJurnal")

    ' Tentukan tanggal posting & nomor bukti
    Dim tglPosting As Date
    tglPosting = Application.WorksheetFunction.EoMonth( _
                    ThisWorkbook.Names("nrPeriodeAwal").RefersToRange.Value, 0)

    Dim noBukti As String
    If voucherPrefix = "" Then voucherPrefix = UCase(Left(kategori, 4))
    noBukti = voucherPrefix & "-" & Format(tglPosting, "yyyymm")

    ' Cek duplikasi
    If tblJ.ListRows.Count > 0 Then
        Dim m As Variant
        m = Application.Match(noBukti, tblJ.ListColumns("NoBukti").DataBodyRange, 0)
        If Not IsError(m) Then
            MsgBox "Voucher " & noBukti & " sudah pernah diposting." & vbCrLf & _
                   "Hapus voucher lama atau gunakan ReversePosting() jika ingin koreksi.", _
                   vbExclamation
            Exit Sub
        End If
    End If

    ' Iterasi template dengan kategori cocok
    Dim row As ListRow
    Dim countAdded As Long: countAdded = 0
    Dim totalDr As Double, totalCr As Double

    Application.ScreenUpdating = False
    For Each row In tmpl.ListRows
        Dim cellKategori As String
        cellKategori = CStr(row.Range.Cells(1, tmpl.ListColumns("Kategori").Index).Value)
        If UCase(Trim(cellKategori)) <> UCase(Trim(kategori)) Then GoTo NextRow

        Dim newRow As ListRow
        Set newRow = tblJ.ListRows.Add
        With newRow.Range
            .Cells(1, tblJ.ListColumns("Tanggal").Index).Value = tglPosting
            .Cells(1, tblJ.ListColumns("NoBukti").Index).Value = noBukti
            .Cells(1, tblJ.ListColumns("Keterangan").Index).Value = _
                row.Range.Cells(1, tmpl.ListColumns("Keterangan").Index).Value
            .Cells(1, tblJ.ListColumns("KodeAkun").Index).Value = _
                row.Range.Cells(1, tmpl.ListColumns("KodeAkun").Index).Value
            .Cells(1, tblJ.ListColumns("Debit").Index).Value = _
                CDbl(row.Range.Cells(1, tmpl.ListColumns("Debit").Index).Value)
            .Cells(1, tblJ.ListColumns("Kredit").Index).Value = _
                CDbl(row.Range.Cells(1, tmpl.ListColumns("Kredit").Index).Value)
            .Cells(1, tblJ.ListColumns("Ref").Index).Value = "AUTO-" & UCase(kategori)
            .Cells(1, tblJ.ListColumns("User").Index).Value = Application.UserName
            .Cells(1, tblJ.ListColumns("Timestamp").Index).Value = Now()
            .Cells(1, tblJ.ListColumns("Status").Index).Value = "Posted"
        End With

        totalDr = totalDr + CDbl(row.Range.Cells(1, tmpl.ListColumns("Debit").Index).Value)
        totalCr = totalCr + CDbl(row.Range.Cells(1, tmpl.ListColumns("Kredit").Index).Value)
        countAdded = countAdded + 1
NextRow:
    Next row
    Application.ScreenUpdating = True

    ' Validasi balance template
    If Round(totalDr - totalCr, 2) <> 0 Then
        MsgBox "PERINGATAN: Template " & kategori & " tidak balance!" & vbCrLf & _
               "Selisih: " & Format(totalDr - totalCr, "#,##0") & vbCrLf & _
               "Sebaiknya hapus voucher " & noBukti & " dan perbaiki template.", _
               vbCritical
    Else
        MsgBox countAdded & " baris jurnal " & kategori & " (" & noBukti & ")" & vbCrLf & _
               "berhasil diposting per " & Format(tglPosting, "dd-mmm-yyyy") & ".", _
               vbInformation
    End If

    LogAudit "POST", "2_JURNAL_UMUM", noBukti, "", _
             countAdded & " rows | " & kategori, noBukti
    Exit Sub
Fail:
    MsgBox "Error PostingFromTemplate: " & Err.Description, vbCritical
End Sub

'================================================================
' Shortcut untuk template-template umum
'================================================================
Public Sub PostingPenyusutan()
    PostingFromTemplate "PENYUSUTAN", "DEP"
End Sub

Public Sub PostingAmortisasi()
    PostingFromTemplate "AMORTISASI", "AMR"
End Sub

Public Sub PostingGaji()
    PostingFromTemplate "GAJI", "PAY"
End Sub

Public Sub PostingAkrualSewa()
    PostingFromTemplate "AKRUAL_SEWA", "ACS"
End Sub

'================================================================
' Reverse Posting: buat voucher balikan untuk noBukti tertentu
'================================================================
Public Sub ReversePosting(ByVal noBukti As String)
    On Error GoTo Fail

    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("2_JURNAL_UMUM").ListObjects("tblJurnal")
    If tbl.ListRows.Count = 0 Then Exit Sub

    Dim ans As VbMsgBoxResult
    ans = MsgBox("Buat voucher balikan untuk " & noBukti & "?" & vbCrLf & _
                 "Voucher asli akan tetap ada — sistem hanya menambah baris reversal.", _
                 vbQuestion + vbYesNo, "Reverse Posting")
    If ans = vbNo Then Exit Sub

    Dim noBuktiRev As String
    noBuktiRev = noBukti & "-REV"

    ' Cek apakah reversal sudah ada
    Dim m As Variant
    m = Application.Match(noBuktiRev, tbl.ListColumns("NoBukti").DataBodyRange, 0)
    If Not IsError(m) Then
        MsgBox "Reversal " & noBuktiRev & " sudah pernah dibuat.", vbExclamation
        Exit Sub
    End If

    Dim countAdded As Long
    Application.ScreenUpdating = False
    Dim row As ListRow, src As Range
    For Each row In tbl.ListRows
        If CStr(row.Range.Cells(1, tbl.ListColumns("NoBukti").Index).Value) = noBukti Then
            Set src = row.Range
            Dim newRow As ListRow
            Set newRow = tbl.ListRows.Add
            With newRow.Range
                .Cells(1, tbl.ListColumns("Tanggal").Index).Value = _
                    src.Cells(1, tbl.ListColumns("Tanggal").Index).Value
                .Cells(1, tbl.ListColumns("NoBukti").Index).Value = noBuktiRev
                .Cells(1, tbl.ListColumns("Keterangan").Index).Value = _
                    "REVERSAL: " & src.Cells(1, tbl.ListColumns("Keterangan").Index).Value
                .Cells(1, tbl.ListColumns("KodeAkun").Index).Value = _
                    src.Cells(1, tbl.ListColumns("KodeAkun").Index).Value
                ' Tukar Debit & Kredit
                .Cells(1, tbl.ListColumns("Debit").Index).Value = _
                    src.Cells(1, tbl.ListColumns("Kredit").Index).Value
                .Cells(1, tbl.ListColumns("Kredit").Index).Value = _
                    src.Cells(1, tbl.ListColumns("Debit").Index).Value
                .Cells(1, tbl.ListColumns("Ref").Index).Value = "REVERSAL"
                .Cells(1, tbl.ListColumns("User").Index).Value = Application.UserName
                .Cells(1, tbl.ListColumns("Timestamp").Index).Value = Now()
                .Cells(1, tbl.ListColumns("Status").Index).Value = "Reversed"
            End With
            countAdded = countAdded + 1
        End If
    Next row
    Application.ScreenUpdating = True

    LogAudit "REVERSE", "2_JURNAL_UMUM", noBuktiRev, noBukti, _
             countAdded & " rows reversed", noBuktiRev

    MsgBox countAdded & " baris reversal (" & noBuktiRev & ") berhasil dibuat.", _
           vbInformation
    Exit Sub
Fail:
    MsgBox "Error ReversePosting: " & Err.Description, vbCritical
End Sub

'================================================================
' Wizard interaktif Reverse Posting
'================================================================
Public Sub ReversePostingPrompt()
    Dim noBukti As String
    noBukti = InputBox("Masukkan No. Bukti yang ingin di-reverse:", _
                       "Reverse Posting", "")
    If Trim(noBukti) = "" Then Exit Sub
    ReversePosting noBukti
End Sub
