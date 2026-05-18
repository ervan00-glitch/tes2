VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'================================================================
' ThisWorkbook (event handler tingkat workbook)
' Salin isi modul ini ke object 'ThisWorkbook' di VBE Project Explorer.
'================================================================
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next

    ' Aktifkan Dashboard
    ThisWorkbook.Worksheets("0_DASHBOARD").Activate
    Range("A1").Select

    ' Set proteksi default (UserInterfaceOnly agar VBA tetap bisa menulis)
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Protect Password:="view", _
                   UserInterfaceOnly:=True, _
                   AllowFiltering:=True, _
                   AllowSorting:=True, _
                   AllowFormattingCells:=True, _
                   AllowInsertingRows:=True, _
                   DrawingObjects:=False
    Next ws

    ' Tampilan minimal (mode "aplikasi")
    Application.DisplayFormulaBar = False
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.DisplayHeadings = False
    End If
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error Resume Next
    If Not PreSaveCheck() Then
        Cancel = True
        MsgBox "Save dibatalkan. Perbaiki masalah balance terlebih dahulu.", _
               vbExclamation, "Pre-Save Check"
    End If
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    Application.DisplayFormulaBar = True
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = True
        ActiveWindow.DisplayHeadings = True
    End If

    LogAudit "EXIT", "Workbook", "", "", "Workbook closed by " & Application.UserName
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    On Error Resume Next
    ' Auto-refresh sheet laporan saat dibuka
    Select Case Sh.Name
        Case "5_LABA_RUGI", "6_NERACA", "7_ARUS_KAS", "4_NERACA_SALDO", "0_DASHBOARD"
            Application.CalculateFull
    End Select
End Sub
