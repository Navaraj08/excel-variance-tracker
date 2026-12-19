# Excel VBA Variance Automation Macro

Add this module to `Budget_vs_Actual_Tracker.xlsx` (save as `.xlsm`) via `Alt + F11` → `Insert` → `Module`.

---

## Refresh Data, Apply Variance Colors & Export Board PDF

```vba
Option Explicit

Public Sub RunMonthlyVariancePack()
    Dim wsSummary As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim pdfPath As String

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanUp

    ' 1. Refresh Power Query / external connections
    ThisWorkbook.RefreshAll
    DoEvents
    Application.CalculateFull

    ' 2. Apply clean conditional fill to Status column (H)
    Set wsSummary = ThisWorkbook.Worksheets("Executive_Summary")
    lastRow = wsSummary.Cells(wsSummary.Rows.Count, "A").End(xlUp).Row

    For r = 5 To lastRow
        Select Case wsSummary.Cells(r, "H").Value
            Case "Favorable"
                wsSummary.Cells(r, "H").Interior.Color = RGB(220, 252, 231)
                wsSummary.Cells(r, "H").Font.Color = RGB(22, 101, 52)
            Case "Unfavorable"
                wsSummary.Cells(r, "H").Interior.Color = RGB(254, 226, 226)
                wsSummary.Cells(r, "H").Font.Color = RGB(153, 27, 27)
        End Select
    Next r

    ' 3. Export Executive Summary sheet as PDF
    pdfPath = ThisWorkbook.Path & "\Variance_Pack_" & Format(Date, "yyyy-mm") & ".pdf"
    wsSummary.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=pdfPath, _
        Quality:=xlQualityStandard, _
        OpenAfterPublish:=False

    MsgBox "Monthly variance pack refreshed and exported to:" & vbCrLf & pdfPath, vbInformation

CleanUp:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error running variance pack: " & Err.Description, vbExclamation
    End If
End Sub
```
