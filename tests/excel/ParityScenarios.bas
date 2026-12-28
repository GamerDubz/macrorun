Attribute VB_Name = "ParityScenarios"
Option Explicit

' Setup makes the workbook that every other macro here starts from.
Public Sub Setup()
    Dim s As Worksheet, i As Long
    Set s = Worksheets(1)
    s.Name = "Data"
    s.Range("A1:E1").Value = Array("Id", "Name", "Group", "Amount", "When")
    For i = 1 To 12
        s.Cells(i + 1, 1).Value = i
        s.Cells(i + 1, 2).Value = Split("pear,Apple,fig,Date,kiwi,Lime,plum,melon,Nut,okra,pea,Quince", ",")(i - 1)
        s.Cells(i + 1, 3).Value = Mid("ABCA", (i Mod 4) + 1, 1)
        s.Cells(i + 1, 4).Value = (i * 37 Mod 23) + i / 4
        s.Cells(i + 1, 5).Value = DateSerial(2024, i, 28 + i Mod 3)
    Next
    s.Range("F1").Value = "Double"
    s.Range("F2:F13").Formula = "=D2*2"
    s.Range("D15").Formula = "=SUM(D2:D13)"
    s.Range("E2:E13").NumberFormat = "yyyy-mm-dd"
    Worksheets.Add(After:=s).Name = "Out"
    Worksheets("Out").Range("A1").Formula = "=Data!D15"
    ThisWorkbook.Names.Add Name:="Amounts", RefersTo:="=Data!$D$2:$D$13"
End Sub

Public Sub SortRows()
    With Worksheets("Data")
        .Range("A1:E13").Sort Key1:=.Range("C1"), Order1:=xlAscending, Key2:=.Range("D1"), Order2:=xlDescending, Header:=xlYes
    End With
End Sub

Public Sub InsertAndDelete()
    With Worksheets("Data")
        .Rows(4).Insert
        .Range("A4").Value = "new"
        .Rows("7:8").Delete
        .Columns("C").Insert
        .Range("B2:B3").Delete Shift:=xlShiftUp
        .Range("H2:H4").Insert Shift:=xlShiftToRight
    End With
End Sub

Public Sub CopyAndFill()
    With Worksheets("Data")
        .Range("A1:D5").Copy Destination:=Worksheets("Out").Range("C3")
        .Range("F2:F4").Copy Destination:=.Range("H5")
        .Range("D2:D5").Copy
        Worksheets("Out").Range("J1").PasteSpecial Paste:=xlPasteValues, Transpose:=True
        Application.CutCopyMode = False
        .Range("K1").Value = 1
        .Range("K2").Value = 3
        .Range("K1:K2").AutoFill Destination:=.Range("K1:K6")
        .Range("L1:M1").Value = Array(5, 6)
        .Range("L1:M4").FillDown
    End With
End Sub

Public Sub FindAndReplace()
    Dim c As Range, first As String, n As Long
    With Worksheets("Data")
        Set c = .Range("B2:B13").Find(What:="p", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
        If Not c Is Nothing Then
            first = c.Address
            Do
                n = n + 1
                Worksheets("Out").Cells(n, 3).Value = c.Address(False, False)
                Set c = .Range("B2:B13").FindNext(c)
            Loop While c.Address <> first
        End If
        .Range("B2:B13").Replace What:="e", Replacement:="E", LookAt:=xlPart, MatchCase:=True
    End With
End Sub

Public Sub Totals()
    Dim groups As Object, r As Long, k As Variant, n As Long
    Set groups = CreateObject("Scripting.Dictionary")
    With Worksheets("Data")
        For r = 2 To .Cells(.Rows.Count, 1).End(xlUp).Row
            If Not groups.Exists(.Cells(r, 3).Value) Then groups.Add .Cells(r, 3).Value, 0
            groups(.Cells(r, 3).Value) = groups(.Cells(r, 3).Value) + .Cells(r, 4).Value
        Next
    End With
    For Each k In groups.Keys
        n = n + 1
        Worksheets("Out").Cells(n, 5).Value = k
        Worksheets("Out").Cells(n, 6).Value = groups(k)
    Next
    Worksheets("Out").Range("G1").Value = groups.Count
End Sub

Public Sub Texts()
    Dim o As Range
    Set o = Worksheets("Out").Range("B1")
    o.Offset(0).Value = StrConv("the quick brown fox", vbProperCase)
    o.Offset(1).Value = Format(1234.567, "#,##0.0") & "|" & Format(0.256, "0.0%") & "|" & Format(DateSerial(2024, 2, 29), "dd mmm yyyy")
    o.Offset(2).Value = Join(Split("a;b;;c", ";"), "+")
    o.Offset(3).Value = InStrRev("banana", "an") & "," & InStr(3, "banana", "an") & "," & StrReverse("abc")
    o.Offset(4).Value = Trim("  x  y ") & "." & LTrim("  z") & "." & String(3, "-") & Space(2) & "."
    o.Offset(5).Value = "'quoted"
    o.Offset(6).Value = "12"
    o.Offset(7).Value = "1/2/2024"
    o.Offset(8).Value = "50%"
    o.Offset(9).Value = "TRUE"
    o.Offset(10).Value = Asc("A") & Chr(66) & Hex(255) & Oct(8) & Val("12abc") & CStr(1.5)
    o.Offset(11).Value = Replace("aXbXc", "X", "-", 1, 1) & Left("hello", 2) & Right("hello", 2) & Mid("hello", 2, 3)
    o.Offset(12).Value = "a" & vbLf & "b"
    o.Offset(13).Value = ("abc" Like "a?c") & ("abc" Like "[!a]*") & ("a1" Like "a#")
End Sub

Public Sub Numbers()
    Dim o As Range, i As Integer
    Set o = Worksheets("Out").Range("D1")
    o.Offset(0).Value = Round(2.5) & "," & Round(3.5) & "," & Round(-2.5) & "," & Round(1.005, 2)
    o.Offset(1).Value = CInt(2.5) & "," & CLng(3.5) & "," & Int(-1.5) & "," & Fix(-1.5)
    o.Offset(2).Value = -7 \ 2 & "," & -7 Mod 3 & "," & 7.6 \ 2 & "," & 2 ^ 10
    o.Offset(3).Value = 10 / 4
    o.Offset(4).Value = CCur(1.23456)
    o.Offset(5).Value = CDec("0.1") + CDec("0.2")
    o.Offset(6).Value = (5 And 3) & "," & (5 Or 3) & "," & (5 Xor 3) & "," & (Not 5)
    o.Offset(7).Value = Sgn(-3) & Abs(-3) & Sqr(9)
    On Error Resume Next
    i = 32767
    i = i + 1
    o.Offset(8).Value = Err.Number
    Err.Clear
    i = 1 / 0
    o.Offset(9).Value = Err.Number
    Err.Clear
    i = "x"
    o.Offset(10).Value = Err.Number
    On Error GoTo 0
    o.Offset(11).Value = 0.1 + 0.2
    o.Offset(12).Value = 1E+20
    o.Offset(13).Value = CDbl("1,234.5")
End Sub

Public Sub Dates()
    Dim o As Range, d As Date
    Set o = Worksheets("Out").Range("E1")
    d = DateSerial(2024, 1, 31)
    o.Offset(0).Value = DateAdd("m", 1, d)
    o.Offset(1).Value = DateDiff("d", d, DateSerial(2024, 12, 25))
    o.Offset(2).Value = DateDiff("ww", d, DateSerial(2024, 12, 25))
    o.Offset(3).Value = DatePart("q", d) & Weekday(d) & Weekday(d, vbMonday) & WeekdayName(2, True)
    o.Offset(4).Value = DateSerial(2023, 14, 0)
    o.Offset(5).Value = TimeSerial(25, 61, 0)
    o.Offset(6).Value = CDate("2024-03-05 14:30")
    o.Offset(7).Value2 = CDbl(CDate("2024-03-05 14:30"))
    o.Offset(8).Value = Year(d) & MonthName(Month(d)) & Day(d)
    o.Offset(9).Value = IsDate("30 Feb 2024") & IsDate("29 Feb 2024")
End Sub

Public Sub Formulas()
    With Worksheets("Out")
        .Range("H1").Formula = "=VLOOKUP(5,Data!A2:D13,4,FALSE)"
        .Range("H2").Formula = "=INDEX(Data!B2:B13,MATCH(MAX(Amounts),Amounts,0))"
        .Range("H3").Formula = "=SUMIFS(Data!D2:D13,Data!C2:C13,""A"",Data!A2:A13,"">3"")"
        .Range("H4").Formula = "=COUNTIF(Data!B2:B13,""*e*"")"
        .Range("H5").Formula = "=TEXT(Data!E3,""ddd d mmm yy"")"
        .Range("H6").Formula = "=IFERROR(VLOOKUP(99,Data!A2:D13,4,FALSE),""none"")"
        .Range("H7").Formula = "=SUBTOTAL(9,Data!D2:D13)"
        .Range("H8").Formula = "=SUMPRODUCT((Data!C2:C13=""B"")*Data!D2:D13)"
        .Range("H9").Formula = "=EOMONTH(Data!E2,1)"
        .Range("H10").Formula = "=NETWORKDAYS(Data!E2,Data!E4)"
        .Range("H11").Formula = "=PMT(0.05/12,60,-10000)"
        .Range("H12").Formula = "=1/0"
        .Range("H13").Formula = "=LARGE(Amounts,2)-SMALL(Amounts,2)"
        .Range("H14").Formula = "=SUBSTITUTE(PROPER(Data!B2),""p"",""q"",1)&LEN(Data!B3)"
        .Range("H15").Formula = "=OFFSET(Data!A1,3,1)"
        .Range("H16").Formula = "=INDIRECT(""Data!D""&4)"
        .Range("H17").Formula = "=ROUNDUP(-1.21,1)&ROUNDDOWN(-1.29,1)&MROUND(7,2)&CEILING(2.1,0.5)"
        .Range("H18").Formula = "=MOD(-7,3)&QUOTIENT(-7,3)&INT(-1.5)&TRUNC(-1.5)"
        .Range("H19").Formula = "=RANK(Data!D5,Amounts)"
        .Range("H20").Formula = "=AND(TRUE,1)&OR(FALSE,0)&XOR(TRUE,TRUE)&NOT(0)"
        .Range("I1:I3").FormulaR1C1 = "=RC[-1]"
        .Range("J5:J7").FormulaArray = "=Data!A2:A4*2"
        Worksheets("Data").Range("D2").Value = 1000
    End With
End Sub

Public Sub Sheets3()
    Dim s As Worksheet
    Worksheets("Data").Copy After:=Worksheets("Out")
    ActiveSheet.Name = "It's a copy"
    ActiveSheet.Range("A2").Value = "x"
    Worksheets("Out").Range("A2").Formula = "='It''s a copy'!D15"
    Worksheets("Data").Name = "Source data"
    Worksheets("Out").Move Before:=Worksheets(1)
    Set s = Worksheets.Add(Before:=Worksheets(1))
    s.Name = "Gone"
    Worksheets("Out").Range("A3").Formula = "=Gone!A1"
    Application.DisplayAlerts = False
    s.Delete
    Worksheets("It's a copy").Visible = xlSheetHidden
End Sub

Public Sub Formats()
    With Worksheets("Data")
        .Range("A1:F1").Font.Bold = True
        .Range("A1:F1").Font.Italic = True
        .Range("D2:D13").NumberFormat = "#,##0.00"
        .Range("A15:C15").Merge
        .Range("A15").Value = "Total"
        .Rows(3).Hidden = True
        .Range("B2:B13").ClearContents
        .Range("E2:E4").ClearFormats
        .Range("F2:F3").Clear
    End With
End Sub

Public Sub Arrays()
    Dim v As Variant, t() As Variant, i As Long, j As Long
    v = Worksheets("Data").Range("A2:D13").Value
    ReDim t(1 To UBound(v, 2), 1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        For j = 1 To UBound(v, 2)
            t(j, i) = v(i, j)
        Next
    Next
    Worksheets("Out").Range("C20").Resize(UBound(t, 1), UBound(t, 2)).Value = t
    Worksheets("Out").Range("C26:F27").Value = Array("a", "b", "c")
    Worksheets("Out").Range("C28:C30").Value = Application.Transpose(Array(1, 2, 3))
    Worksheets("Out").Range("C31").Value = Application.WorksheetFunction.Sum(Worksheets("Data").Range("D2:D13"))
End Sub

Public Sub Filters()
    Dim c As Range, n As Long
    With Worksheets("Data")
        .Range("A1:F13").AutoFilter Field:=3, Criteria1:="A"
        For Each c In .Range("A2:A13").SpecialCells(xlCellTypeVisible)
            n = n + 1
            Worksheets("Out").Cells(n, 11).Value = c.Value
        Next
    End With
End Sub

Public Sub Duplicates()
    With Worksheets("Out")
        .Range("L1:M6").Value = Worksheets("Data").Range("C2:D7").Value
        .Range("L1:M6").RemoveDuplicates Columns:=1, Header:=xlNo
        .Range("O1").Value = "a,b;c"
        .Range("O2").Value = "d,e"
        .Range("O1:O2").TextToColumns Destination:=.Range("P1"), DataType:=xlDelimited, Comma:=True
    End With
End Sub

Public Sub CutCells()
    With Worksheets("Data")
        .Range("D2:D4").Cut Destination:=.Range("H20")
        Worksheets("Out").Range("B2").Formula = "=SUM(Data!H20:H22)"
        .Range("A5:A6").Cut Destination:=Worksheets("Out").Range("B5")
    End With
End Sub

Public Sub Regions()
    With Worksheets("Out")
        .Range("B1").Value = Worksheets("Data").Range("A1").CurrentRegion.Address
        .Range("B2").Value = Worksheets("Data").UsedRange.Address
        .Range("B3").Value = Worksheets("Data").Range("A1").End(xlDown).Address
        .Range("B4").Value = Union(.Range("A1"), .Range("C3:D4")).Address
        .Range("B5").Value = Intersect(.Range("A1:D9"), .Range("C3:F20")).Address
        .Range("B6").Value = .Range("C3:F9").Offset(1, 2).Resize(2).Address(RowAbsolute:=False)
        .Range("B7").Value = Worksheets("Data").Range("F4").FormulaR1C1
        .Range("B8").Value = .Range("B2:D5").Cells(5).Address & .Range("B2:D5").Count
        ' Text is #### in Excel when the column is too narrow.
        Worksheets("Data").Columns("E").ColumnWidth = 20
        .Range("B9").Value = Worksheets("Data").Range("E2").Text
    End With
End Sub

Public Sub Control()
    Dim i As Long, s As String, c As New Collection, v As Variant
    For i = 10 To 1 Step -3
        s = s & i & " "
    Next
    s = s & i
    Do Until i > 2
        i = i + 1
        If i = 0 Then GoTo Skip
        s = s & "|" & i
Skip:
    Loop
    Select Case i
        Case Is < 0: s = s & "neg"
        Case 1, 3 To 5: s = s & "mid"
        Case Else: s = s & "else"
    End Select
    c.Add "x", "k1"
    c.Add "y", "k2", Before:=1
    For Each v In c
        s = s & v
    Next
    s = s & c("k1") & c.Count
    On Error GoTo Failed
    s = s & c("none")
    Exit Sub
Failed:
    Worksheets("Out").Range("B1").Value = s & " " & Err.Number
End Sub
