VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet_Dashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'================================================================
' Sheet 0_DASHBOARD — code-behind
' Tujuan:
'   • Slicer periode di cell K3 → otomatis update nrPeriodeAwal/Akhir
'   • Mode komparasi di cell M3 → otomatis update nrPembAwal/Akhir
'================================================================
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo Cleanup
    Application.EnableEvents = False

    ' Cell K3 = pilihan periode (format "May 2026" atau tanggal)
    If Not Intersect(Target, Me.Range("K3")) Is Nothing Then
        UpdatePeriodeDariSlicer Target.Value
    End If

    ' Cell M3 = mode komparasi (MoM / YoY / YTD)
    If Not Intersect(Target, Me.Range("M3")) Is Nothing Then
        UpdateModeKomparasi CStr(Target.Value)
    End If

Cleanup:
    Application.EnableEvents = True
End Sub

'================================================================
' Helper: parse string periode → set nrPeriodeAwal/Akhir
'================================================================
Private Sub UpdatePeriodeDariSlicer(ByVal val As Variant)
    On Error GoTo Fail
    Dim tglAkhir As Date
    Dim parsed As Variant
    parsed = ParsePeriode(val)
    If Not IsDate(parsed) Then Exit Sub

    tglAkhir = Application.WorksheetFunction.EoMonth(CDate(parsed), 0)
    ThisWorkbook.Names("nrPeriodeAwal").RefersToRange.Value = _
        DateSerial(Year(tglAkhir), Month(tglAkhir), 1)
    ThisWorkbook.Names("nrPeriodeAkhir").RefersToRange.Value = tglAkhir

    LogAudit "PERIODE_CHANGE", Me.Name, "K3", "", _
             Format(tglAkhir, "mmm-yyyy")
    Exit Sub
Fail:
    Debug.Print "UpdatePeriodeDariSlicer error: " & Err.Description
End Sub

'================================================================
' Coba parse string ke tanggal — flexible
'================================================================
Private Function ParsePeriode(ByVal val As Variant) As Variant
    On Error Resume Next
    If IsDate(val) Then ParsePeriode = CDate(val): Exit Function

    Dim s As String
    s = Trim(CStr(val))
    If s = "" Then ParsePeriode = Empty: Exit Function

    ' "May 2026" / "May-2026" / "Mei 2026"
    Dim tryDate As Date
    tryDate = CDate("01-" & Replace(s, "-", " "))
    If Err.Number = 0 Then ParsePeriode = tryDate: Exit Function

    ParsePeriode = Empty
End Function

'================================================================
' Helper: Mode komparasi → set nrPembAwal/Akhir
'================================================================
Private Sub UpdateModeKomparasi(ByVal mode As String)
    On Error GoTo Fail

    Dim periodeAwal As Date
    periodeAwal = ThisWorkbook.Names("nrPeriodeAwal").RefersToRange.Value

    Dim pAwal As Date, pAkhir As Date

    Select Case UCase(Trim(mode))
        Case "YOY", "YEAR ON YEAR"
            pAwal = DateSerial(Year(periodeAwal) - 1, Month(periodeAwal), 1)
            pAkhir = Application.WorksheetFunction.EoMonth(pAwal, 0)
        Case "MOM", "MONTH ON MONTH"
            pAwal = DateSerial(Year(periodeAwal), Month(periodeAwal) - 1, 1)
            pAkhir = Application.WorksheetFunction.EoMonth(pAwal, 0)
        Case "YTD", "YEAR TO DATE"
            pAwal = DateSerial(Year(periodeAwal), 1, 1)
            pAkhir = ThisWorkbook.Names("nrPeriodeAkhir").RefersToRange.Value
        Case Else
            Exit Sub  ' "Custom" — biarkan user atur manual
    End Select

    ThisWorkbook.Names("nrPembAwal").RefersToRange.Value = pAwal
    ThisWorkbook.Names("nrPembAkhir").RefersToRange.Value = pAkhir

    LogAudit "PEMB_MODE", Me.Name, "M3", "", _
             mode & " → " & Format(pAwal, "mmm-yyyy") & " s.d. " & Format(pAkhir, "mmm-yyyy")
    Exit Sub
Fail:
    Debug.Print "UpdateModeKomparasi error: " & Err.Description
End Sub
