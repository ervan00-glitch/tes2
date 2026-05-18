Attribute VB_Name = "Module_PeriodMgmt"
'================================================================
' Module_PeriodMgmt
' Tujuan : Menutup buku, membuka periode baru, snapshot,
'          dan roll-forward saldo awal.
'================================================================
Option Explicit

'================================================================
' TUTUP BUKU — set nrLastClosed = nrPeriodeAkhir
'================================================================
Public Sub TutupBuku()
    On Error GoTo Fail
    Dim periodEnd As Date
    periodEnd = ThisWorkbook.Names("nrPeriodeAkhir").RefersToRange.Value

    If MsgBox("Tutup buku per " & Format(periodEnd, "dd-mmm-yyyy") & "?" & vbCrLf & _
              "Setelah ditutup, transaksi pada periode tersebut tidak bisa diubah.", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Tutup Buku") = vbNo Then Exit Sub

    ' Pastikan jurnal balance
    Dim selisih As Double
    If Not IsJurnalBalanced(selisih) Then
        MsgBox "Tutup buku DIBATALKAN: jurnal tidak balance." & vbCrLf & _
               "Selisih: " & Format(selisih, "#,##0"), vbCritical
        Exit Sub
    End If

    ' Set nrLastClosed
    ThisWorkbook.Names("nrLastClosed").RefersToRange.Value = periodEnd

    ' Tandai semua jurnal periode ini sebagai 'Closed'
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("2_JURNAL_UMUM").ListObjects("tblJurnal")
    Dim row As ListRow
    Application.ScreenUpdating = False
    For Each row In tbl.ListRows
        Dim t As Variant
        t = row.Range.Cells(1, tbl.ListColumns("Tanggal").Index).Value
        If IsDate(t) Then
            If CDate(t) <= periodEnd Then
                row.Range.Cells(1, tbl.ListColumns("Status").Index).Value = "Closed"
            End If
        End If
    Next row
    Application.ScreenUpdating = True

    LogAudit "CLOSE", "Workbook", "", "", _
             "Tutup buku per " & Format(periodEnd, "dd-mmm-yyyy")
    MsgBox "Buku berhasil ditutup per " & Format(periodEnd, "dd-mmm-yyyy") & ".", _
           vbInformation
    Exit Sub
Fail:
    MsgBox "Error TutupBuku: " & Err.Description, vbCritical
End Sub

'================================================================
' BUKA PERIODE BARU — set nrPeriodeAwal/Akhir ke bulan setelah
' nrLastClosed; auto-set comparative ke bulan sebelumnya.
'================================================================
Public Sub BukaPeriodeBaru()
    On Error GoTo Fail
    Dim lastClosed As Date
    lastClosed = ThisWorkbook.Names("nrLastClosed").RefersToRange.Value

    If lastClosed = 0 Then
        MsgBox "Belum ada periode yang ditutup. Silakan tutup buku terlebih dahulu.", _
               vbExclamation
        Exit Sub
    End If

    Dim newStart As Date, newEnd As Date
    newStart = lastClosed + 1
    newEnd = Application.WorksheetFunction.EoMonth(newStart, 0)

    ThisWorkbook.Names("nrPeriodeAwal").RefersToRange.Value = newStart
    ThisWorkbook.Names("nrPeriodeAkhir").RefersToRange.Value = newEnd

    ' Auto-set comparative ke bulan yang baru saja ditutup
    ThisWorkbook.Names("nrPembAwal").RefersToRange.Value = _
        DateSerial(Year(lastClosed), Month(lastClosed), 1)
    ThisWorkbook.Names("nrPembAkhir").RefersToRange.Value = lastClosed

    LogAudit "OPEN", "Workbook", "", "", _
             "Buka periode " & Format(newStart, "mmm-yyyy")

    MsgBox "Periode " & Format(newStart, "mmm-yyyy") & " berhasil dibuka." & vbCrLf & _
           "Periode pembanding diset ke " & Format(lastClosed, "mmm-yyyy") & ".", _
           vbInformation
    Exit Sub
Fail:
    MsgBox "Error BukaPeriodeBaru: " & Err.Description, vbCritical
End Sub

'================================================================
' SNAPSHOT: copy sheet laporan → values-only, very-hidden
'================================================================
Public Sub MakeSnapshot()
    On Error GoTo Fail

    Dim periodLabel As String
    periodLabel = Format(ThisWorkbook.Names("nrPeriodeAkhir").RefersToRange.Value, "yyyy_mm")

    Dim sourceSheets As Variant
    sourceSheets = Array("4_NERACA_SALDO", "5_LABA_RUGI", _
                         "6_NERACA", "7_ARUS_KAS", "8_CALK")

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim s As Variant
    For Each s In sourceSheets
        Dim base As String
        base = "SNAP_" & periodLabel & "_" & Right(CStr(s), Len(CStr(s)) - 2)

        ' Hapus snapshot lama untuk periode yang sama (override)
        On Error Resume Next
        ThisWorkbook.Worksheets(base).Delete
        On Error GoTo Fail

        ThisWorkbook.Worksheets(CStr(s)).Copy _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)

        Dim newSheet As Worksheet
        Set newSheet = ActiveSheet
        newSheet.Name = base

        ' Convert formula → values
        With newSheet.UsedRange
            .Copy
            .PasteSpecial xlPasteValues
        End With
        Application.CutCopyMode = False

        newSheet.Tab.Color = RGB(150, 150, 150)
        newSheet.Visible = xlSheetVeryHidden
    Next s

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    LogAudit "SNAPSHOT", "Workbook", "", "", "Snapshot " & periodLabel
    MsgBox "Snapshot " & periodLabel & " berhasil dibuat (very hidden).", vbInformation
    Exit Sub
Fail:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error MakeSnapshot: " & Err.Description, vbCritical
End Sub

'================================================================
' ROLL-FORWARD: copy saldo akhir periode → SaldoAwal di tblCOA
' Disarankan dijalankan setelah Tutup Buku tahun fiskal (Des).
'================================================================
Public Sub RollForwardSaldoAwal()
    On Error GoTo Fail

    Dim ans As VbMsgBoxResult
    ans = MsgBox("Roll-forward saldo akhir periode → Saldo Awal di tblCOA?" & vbCrLf & _
                 "Operasi ini akan MENIMPA SaldoAwalDr/Cr di tblCOA." & vbCrLf & _
                 "Disarankan hanya dijalankan saat tahun fiskal baru.", _
                 vbQuestion + vbYesNo + vbDefaultButton2, _
                 "Roll-Forward Saldo Awal")
    If ans = vbNo Then Exit Sub

    Dim wsCOA As Worksheet
    Set wsCOA = ThisWorkbook.Worksheets("1_COA")
    Dim tblCOA As ListObject
    Set tblCOA = wsCOA.ListObjects("tblCOA")

    Dim wsNS As Worksheet
    Set wsNS = ThisWorkbook.Worksheets("4_NERACA_SALDO")

    Application.ScreenUpdating = False
    Dim updated As Long: updated = 0

    Dim row As ListRow
    For Each row In tblCOA.ListRows
        Dim level As Variant
        level = row.Range.Cells(1, tblCOA.ListColumns("Level").Index).Value
        If CLng(level) <> 4 Then GoTo NextRow

        Dim kode As String
        kode = CStr(row.Range.Cells(1, tblCOA.ListColumns("Kode").Index).Value)

        ' Cari saldo akhir di sheet 4_NERACA_SALDO (kolom B = Kode, J = SaldoAkhDr, K = SaldoAkhCr)
        Dim r As Long, lastRow As Long, foundDr As Double, foundCr As Double
        lastRow = wsNS.Cells(wsNS.Rows.Count, "B").End(xlUp).Row
        foundDr = 0: foundCr = 0
        For r = 8 To lastRow
            If CStr(wsNS.Cells(r, "B").Value) = kode Then
                foundDr = CDbl(Nz(wsNS.Cells(r, "J").Value, 0))
                foundCr = CDbl(Nz(wsNS.Cells(r, "K").Value, 0))
                Exit For
            End If
        Next r

        row.Range.Cells(1, tblCOA.ListColumns("SaldoAwalDr").Index).Value = foundDr
        row.Range.Cells(1, tblCOA.ListColumns("SaldoAwalCr").Index).Value = foundCr
        updated = updated + 1
NextRow:
    Next row

    Application.ScreenUpdating = True
    LogAudit "ROLLFORWARD", "1_COA", "", "", updated & " akun di-update"
    MsgBox "Roll-forward selesai. " & updated & " akun di-update.", vbInformation
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "Error RollForwardSaldoAwal: " & Err.Description, vbCritical
End Sub

'================================================================
' Helper: NZ (null/empty → 0)
'================================================================
Private Function Nz(v As Variant, Optional ByVal defVal As Variant = 0) As Variant
    If IsNull(v) Then
        Nz = defVal
    ElseIf IsEmpty(v) Then
        Nz = defVal
    ElseIf IsNumeric(v) Then
        Nz = v
    ElseIf Trim(CStr(v)) = "" Then
        Nz = defVal
    Else
        Nz = v
    End If
End Function
