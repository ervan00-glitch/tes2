Attribute VB_Name = "Module_Validation"
'================================================================
' Module_Validation
' Tujuan : Memastikan integritas data jurnal sebelum disimpan.
'          • Cek total Debit = Kredit
'          • Cek setiap voucher balance
'          • Cek akun aktif & non-header
'          • Cek tanggal di dalam periode atau setelah closing
'================================================================
Option Explicit

'================================================================
' Cek total Debit = Kredit di seluruh tblJurnal
'================================================================
Public Function IsJurnalBalanced(Optional ByRef selisih As Double = 0) As Boolean
    Dim tbl As ListObject
    Set tbl = GetJurnalTable()
    If tbl Is Nothing Then
        IsJurnalBalanced = True
        Exit Function
    End If

    Dim totDr As Double, totCr As Double
    On Error Resume Next
    totDr = Application.WorksheetFunction.Sum(tbl.ListColumns("Debit").DataBodyRange)
    totCr = Application.WorksheetFunction.Sum(tbl.ListColumns("Kredit").DataBodyRange)
    On Error GoTo 0

    selisih = Round(totDr - totCr, 2)
    IsJurnalBalanced = (selisih = 0)
End Function

'================================================================
' Cek satu voucher balance
'================================================================
Public Function IsVoucherBalanced(ByVal noBukti As String) As Boolean
    Dim tbl As ListObject
    Set tbl = GetJurnalTable()
    If tbl Is Nothing Then IsVoucherBalanced = True: Exit Function
    If tbl.ListRows.Count = 0 Then IsVoucherBalanced = True: Exit Function

    Dim totDr As Double, totCr As Double
    totDr = Application.WorksheetFunction.SumIfs( _
                tbl.ListColumns("Debit").DataBodyRange, _
                tbl.ListColumns("NoBukti").DataBodyRange, noBukti)
    totCr = Application.WorksheetFunction.SumIfs( _
                tbl.ListColumns("Kredit").DataBodyRange, _
                tbl.ListColumns("NoBukti").DataBodyRange, noBukti)

    IsVoucherBalanced = (Round(totDr - totCr, 2) = 0)
End Function

'================================================================
' Cek akun aktif & bukan header
'================================================================
Public Function IsAccountActive(ByVal kode As String) As Boolean
    On Error GoTo Fail
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("1_COA").ListObjects("tblCOA")
    If tbl.ListRows.Count = 0 Then IsAccountActive = False: Exit Function

    Dim m As Variant
    m = Application.Match(kode, tbl.ListColumns("Kode").DataBodyRange, 0)
    If IsError(m) Then IsAccountActive = False: Exit Function

    Dim row As ListRow
    Set row = tbl.ListRows(CLng(m))

    Dim aktif As Boolean, isHeader As Boolean
    aktif = (UCase(CStr(row.Range.Cells(1, tbl.ListColumns("Aktif").Index).Value)) = "TRUE")
    isHeader = (UCase(CStr(row.Range.Cells(1, tbl.ListColumns("IsHeader").Index).Value)) = "TRUE")

    IsAccountActive = (aktif And Not isHeader)
    Exit Function
Fail:
    IsAccountActive = False
End Function

'================================================================
' Pre-save check: dipanggil dari Workbook_BeforeSave
' Return TRUE untuk lanjutkan save, FALSE untuk batalkan.
'================================================================
Public Function PreSaveCheck() As Boolean
    Dim selisih As Double
    If IsJurnalBalanced(selisih) Then
        PreSaveCheck = True
        Exit Function
    End If

    Dim ans As VbMsgBoxResult
    ans = MsgBox("Jurnal Umum tidak balance." & vbCrLf & _
                 "Selisih Debit-Kredit = " & Format(selisih, "#,##0") & vbCrLf & vbCrLf & _
                 "Apakah Anda tetap ingin menyimpan workbook?", _
                 vbExclamation + vbYesNo + vbDefaultButton2, _
                 "Pre-Save Check")
    PreSaveCheck = (ans = vbYes)
End Function

'================================================================
' Cek apakah tanggal masih boleh diedit (di luar periode tertutup)
'================================================================
Public Function IsDateEditable(ByVal tgl As Variant) As Boolean
    If Not IsDate(tgl) Then IsDateEditable = True: Exit Function

    Dim lastClosed As Date
    On Error Resume Next
    lastClosed = ThisWorkbook.Names("nrLastClosed").RefersToRange.Value
    On Error GoTo 0

    If lastClosed = 0 Then
        IsDateEditable = True
    Else
        IsDateEditable = (CDate(tgl) > lastClosed)
    End If
End Function

'================================================================
' Helper: dapatkan tabel tblJurnal
'================================================================
Public Function GetJurnalTable() As ListObject
    On Error Resume Next
    Set GetJurnalTable = ThisWorkbook.Worksheets("2_JURNAL_UMUM").ListObjects("tblJurnal")
    On Error GoTo 0
End Function
