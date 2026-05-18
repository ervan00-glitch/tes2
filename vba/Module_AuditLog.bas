Attribute VB_Name = "Module_AuditLog"
'================================================================
' Module_AuditLog
' Tujuan : Mencatat setiap aksi penting (insert/update/delete/post/
'          close) ke sheet 9_AUDIT_LOG (tblAuditLog).
'================================================================
Option Explicit

Private Const SHEET_LOG As String = "9_AUDIT_LOG"
Private Const TABLE_LOG As String = "tblAuditLog"
Private Const PASS_LOG As String = "audit"

'================================================================
' Tulis 1 baris audit log
'================================================================
Public Sub LogAudit(ByVal aksi As String, _
                    ByVal sheetName As String, _
                    ByVal rng As String, _
                    ByVal oldVal As Variant, _
                    ByVal newVal As Variant, _
                    Optional ByVal voucher As String = "")
    On Error GoTo Fail

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_LOG)

    ' UserInterfaceOnly:=True memungkinkan VBA tetap menulis walau sheet di-protect
    ws.Protect Password:=PASS_LOG, UserInterfaceOnly:=True

    Dim tbl As ListObject
    Set tbl = ws.ListObjects(TABLE_LOG)

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add

    With newRow.Range
        .Cells(1, tbl.ListColumns("Timestamp").Index).Value = Now()
        .Cells(1, tbl.ListColumns("User").Index).Value = Application.UserName
        .Cells(1, tbl.ListColumns("Aksi").Index).Value = aksi
        .Cells(1, tbl.ListColumns("Sheet").Index).Value = sheetName
        .Cells(1, tbl.ListColumns("Range").Index).Value = rng
        .Cells(1, tbl.ListColumns("OldValue").Index).Value = SafeStr(oldVal)
        .Cells(1, tbl.ListColumns("NewValue").Index).Value = SafeStr(newVal)
        .Cells(1, tbl.ListColumns("Voucher").Index).Value = voucher
    End With

    Exit Sub
Fail:
    ' Tidak boleh mengganggu aksi utama jika logging gagal.
    Debug.Print "LogAudit error: " & Err.Description
End Sub

'================================================================
' Aman-konversi value ke string (handle Error / Empty / Date)
'================================================================
Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Then
        SafeStr = "#ERR"
    ElseIf IsNull(v) Then
        SafeStr = ""
    ElseIf IsEmpty(v) Then
        SafeStr = ""
    ElseIf IsDate(v) Then
        SafeStr = Format(CDate(v), "yyyy-mm-dd hh:nn:ss")
    Else
        SafeStr = CStr(v)
    End If
End Function

'================================================================
' Bersihkan log lama (lebih dari N hari) — pemeliharaan rutin
'================================================================
Public Sub PurgeOldLogs(Optional ByVal keepDays As Long = 365)
    On Error GoTo Fail
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_LOG)
    ws.Protect Password:=PASS_LOG, UserInterfaceOnly:=True

    Dim tbl As ListObject
    Set tbl = ws.ListObjects(TABLE_LOG)
    If tbl.ListRows.Count = 0 Then Exit Sub

    Dim cutoff As Date
    cutoff = Now() - keepDays

    Dim i As Long
    For i = tbl.ListRows.Count To 1 Step -1
        Dim t As Variant
        t = tbl.ListRows(i).Range.Cells(1, 1).Value
        If IsDate(t) Then
            If CDate(t) < cutoff Then tbl.ListRows(i).Delete
        End If
    Next i

    MsgBox "Audit log lama (>" & keepDays & " hari) berhasil dibersihkan.", vbInformation
    Exit Sub
Fail:
    MsgBox "Error PurgeOldLogs: " & Err.Description, vbCritical
End Sub
