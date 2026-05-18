Attribute VB_Name = "Module_Navigation"
'================================================================
' Module_Navigation
' Tujuan : Subroutine pemindah-sheet untuk dipasang ke
'          tombol/shape di Dashboard atau ribbon custom.
' Author : Sistem Akuntansi Otomatis (blueprint v1.5)
'================================================================
Option Explicit

Public Sub goDashboard()
    NavigateTo "0_DASHBOARD"
End Sub

Public Sub goCOA()
    NavigateTo "1_COA"
End Sub

Public Sub goJurnal()
    NavigateTo "2_JURNAL_UMUM"
End Sub

Public Sub goBukuBesar()
    NavigateTo "3_BUKU_BESAR"
End Sub

Public Sub goNeracaSaldo()
    NavigateTo "4_NERACA_SALDO"
End Sub

Public Sub goLabaRugi()
    NavigateTo "5_LABA_RUGI"
End Sub

Public Sub goNeraca()
    NavigateTo "6_NERACA"
End Sub

Public Sub goArusKas()
    NavigateTo "7_ARUS_KAS"
End Sub

Public Sub goCALK()
    NavigateTo "8_CALK"
End Sub

Public Sub goAuditLog()
    NavigateTo "9_AUDIT_LOG"
End Sub

Public Sub goParam()
    NavigateTo "10_PARAM"
End Sub

'----------------------------------------------------------------
' Helper: pindah sheet dengan aman (auto unhide jika perlu).
'----------------------------------------------------------------
Private Sub NavigateTo(ByVal sheetName As String, _
                       Optional ByVal cellAddr As String = "A1")
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Sheet '" & sheetName & "' tidak ditemukan.", vbExclamation, "Navigasi"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    ws.Activate
    On Error Resume Next
    ws.Range(cellAddr).Select
    On Error GoTo 0
    Application.ScreenUpdating = True

    ' Optional: log navigasi (komentari jika tidak ingin penuhi audit log)
    On Error Resume Next
    LogAudit "NAV", sheetName, cellAddr, "", "Open via tombol"
    On Error GoTo 0
End Sub

'----------------------------------------------------------------
' Tombol toggle: tampilkan/sembunyikan sheet rahasia
'----------------------------------------------------------------
Public Sub ToggleAuditLog()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("9_AUDIT_LOG")
    If ws.Visible = xlSheetVisible Then
        ws.Visible = xlSheetVeryHidden
    Else
        ws.Visible = xlSheetVisible
        ws.Activate
    End If
End Sub

Public Sub ToggleParam()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("10_PARAM")
    If ws.Visible = xlSheetVisible Then
        ws.Visible = xlSheetVeryHidden
    Else
        ws.Visible = xlSheetVisible
        ws.Activate
    End If
End Sub
