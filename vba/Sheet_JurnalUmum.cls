VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet_JurnalUmum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'================================================================
' Sheet 2_JURNAL_UMUM — code-behind sheet
' Salin isi modul ini ke object 'Sheet (2_JURNAL_UMUM)' di VBE.
'
' Tugas:
'   • Snapshot old value sebelum diubah
'   • Anti-backdate (block edit periode yang sudah ditutup)
'   • Auto-fill metadata (User, Timestamp) saat baris baru
'   • Tulis audit log
'================================================================
Option Explicit

Private oldValues As Object       ' Scripting.Dictionary
Private suppressEvents As Boolean

'================================================================
' Snapshot value sebelum diubah
'================================================================
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error Resume Next
    If oldValues Is Nothing Then Set oldValues = CreateObject("Scripting.Dictionary")
    oldValues.RemoveAll
    Dim c As Range
    For Each c In Target
        oldValues(c.Address) = c.Value
        If oldValues.Count > 50 Then Exit For
    Next c
End Sub

'================================================================
' Validasi & audit saat user edit cell
'================================================================
Private Sub Worksheet_Change(ByVal Target As Range)
    If suppressEvents Then Exit Sub
    On Error GoTo Cleanup

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = Me.ListObjects("tblJurnal")
    On Error GoTo Cleanup
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim rngCheck As Range
    Set rngCheck = Intersect(Target, tbl.DataBodyRange)
    If rngCheck Is Nothing Then Exit Sub

    Application.EnableEvents = False
    suppressEvents = True

    Dim cell As Range
    Dim colTanggal As Long, colUser As Long, colTime As Long
    colTanggal = tbl.ListColumns("Tanggal").Index + tbl.HeaderRowRange.Column - 1
    colUser = tbl.ListColumns("User").Index + tbl.HeaderRowRange.Column - 1
    colTime = tbl.ListColumns("Timestamp").Index + tbl.HeaderRowRange.Column - 1

    For Each cell In rngCheck
        ' --- Anti-backdate ---
        Dim lastClosed As Date
        lastClosed = ThisWorkbook.Names("nrLastClosed").RefersToRange.Value
        Dim rowDate As Variant
        rowDate = Me.Cells(cell.Row, colTanggal).Value
        If lastClosed > 0 And IsDate(rowDate) Then
            If CDate(rowDate) <= lastClosed Then
                Application.Undo
                MsgBox "Periode " & Format(rowDate, "mmm-yyyy") & _
                       " sudah ditutup. Edit/insert tidak diperbolehkan." & vbCrLf & _
                       "Hubungi admin untuk membuka kembali periode jika perlu.", _
                       vbExclamation, "Periode Tertutup"
                GoTo Cleanup
            End If
        End If

        ' --- Auto-fill User & Timestamp ---
        If Trim(CStr(Me.Cells(cell.Row, colUser).Value)) = "" Then
            Me.Cells(cell.Row, colUser).Value = Application.UserName
        End If
        If Not IsDate(Me.Cells(cell.Row, colTime).Value) Then
            Me.Cells(cell.Row, colTime).Value = Now()
        End If

        ' --- Audit log ---
        Dim oldVal As Variant
        oldVal = ""
        If Not oldValues Is Nothing Then
            If oldValues.Exists(cell.Address) Then oldVal = oldValues(cell.Address)
        End If

        Dim voucher As String
        Dim colNoBukti As Long
        colNoBukti = tbl.ListColumns("NoBukti").Index + tbl.HeaderRowRange.Column - 1
        voucher = CStr(Me.Cells(cell.Row, colNoBukti).Value)

        LogAudit "UPDATE", Me.Name, cell.Address, oldVal, cell.Value, voucher
    Next cell

Cleanup:
    suppressEvents = False
    Application.EnableEvents = True
End Sub

'================================================================
' Hapus baris → log delete
'================================================================
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    On Error Resume Next
    Dim tbl As ListObject
    Set tbl = Me.ListObjects("tblJurnal")
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    If Not Intersect(Target, tbl.DataBodyRange) Is Nothing Then
        ' Tampilkan menu khusus jika perlu (saat ini hanya pasifit)
        ' Implementasi mendalam dapat ditambahkan di iterasi berikutnya.
    End If
End Sub
