Attribute VB_Name = "LedgerScenarios"
Option Explicit

Public Sub BuildSummary()
    Dim sales As Worksheet, report As Worksheet, data As Variant
    Dim row As Long, subtotal As Currency
    Set sales = ThisWorkbook.Worksheets("Sales")
    Set report = ThisWorkbook.Worksheets("Report")
    data = sales.Range("B2:C5").Value2
    For row = LBound(data, 1) To UBound(data, 1)
        subtotal = subtotal + data(row, 1) * data(row, 2)
    Next row
    With report
        .Range("A1:B1").Value2 = Array("Metric", "Value")
        .Range("A2").Value2 = "Total"
        .Range("B2").Value = subtotal
        .Range("B2").NumberFormat = "0.00"
        .Range("A3").Value2 = "North quantity"
        .Range("B3").Formula = "=SUMIF(Sales!D2:D5,""North"",Sales!B2:B5)"
        .Range("A4").Value2 = "Average price"
        .Range("B4").Formula = "=AVERAGE(Sales!C2:C5)"
        .Range("A5").Value2 = "Text unchanged"
        .Range("B5").NumberFormat = "@"
        .Range("B5").Value2 = "00125"
        .Range("A1:B1").Font.Bold = True
    End With
End Sub

Public Sub TransformRanges()
    Dim sales As Worksheet, report As Worksheet
    Set sales = ThisWorkbook.Worksheets("Sales")
    Set report = ThisWorkbook.Worksheets("Report")
    report.Range("D1:E4").Value2 = sales.Range("B2:C5").Value2
    report.Range("F1").FormulaR1C1 = "=RC[-2]*RC[-1]"
    report.Range("F1:F4").FillDown
    report.Range("F5").Formula = "=SUM(F1:F4)"
    report.Range("D2").NumberFormat = "0.00"
    report.Range("E2").Font.Italic = True
    report.Range("D3:E3").ClearContents
    report.Range("G1").Value = DateSerial(2025, 7, 4)
    report.Range("G1").NumberFormat = "yyyy-mm-dd"
    report.Range("G2").Value2 = True
    report.Range("G3").Formula = "=IFERROR(1/0,""safe"")"
End Sub

Public Sub ManipulateSheet()
    Dim detail As Worksheet
    Set detail = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Report"))
    detail.Name = "Details"
    detail.Range("A1").Value2 = "Original"
    detail.Range("B1").Value2 = 7
    detail.Range("A2").Formula = "=B1*3"
    detail.Range("A1").EntireRow.Insert
    detail.Range("A1").Value2 = "Inserted"
    detail.Range("B3").Formula = "=SUM(B1:B2)"
    detail.Rows(2).Hidden = True
    detail.Range("A1:B1").Font.Bold = True
End Sub
