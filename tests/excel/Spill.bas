Attribute VB_Name = "M"
Sub Go()
    Dim s: Set s = ActiveSheet
    Dim g: Set g = Worksheets.Add(After:=s): g.Name = "Log": s.Activate
    s.Range("A1") = 3: s.Range("A2") = 1: s.Range("A3") = 2: s.Range("A4") = 1
    s.Range("C1").Formula2 = "=SORT(A1:A4)"
    s.Range("D1").Formula2 = "=SUM(C1#)*2"
    s.Range("E1").Formula2 = "=UNIQUE(C1#)&""x"""
    s.Range("F1").Formula2 = "=LET(a,A1:A4,MAP(a,LAMBDA(v,v*10)))"
    s.Range("G1").Formula2 = "=SUM(A1:A4)"
    s.Range("H1").Formula = "=SORT(A1:A4)"
    s.Range("J1").Formula2 = "=SEQUENCE(2,3)"
    s.Range("N1").Formula2 = "=BYROW(J1#,SUM)"
    s.Range("P2").Value = "stop"
    s.Range("P1").Formula2 = "=SEQUENCE(3)"
    s.Range("R1").Formula2 = "=XLOOKUP(2,A1:A4,A1:B4)"
    s.Range("S5").Formula2R1C1 = "=TRANSPOSE(RC[-18]:R[1]C[-18])"
    Show "start"
    s.Range("P2").ClearContents: Show "cleared"
    s.Range("E2").Value = "in the way": Show "blocked"
    s.Range("E2").ClearContents
    s.Range("A4").Value = 9: Show "changed"
    s.Rows(2).Insert: Show "row in"
    s.Rows(2).Delete: Show "row out"
    s.Range("C1").Copy s.Range("T1"): Show "copied"
    s.Range("C1").ClearContents: Show "start gone"
    s.Range("C1").Formula2 = "=FILTER(A1:A4,A1:A4>2)": Show "filter"
End Sub
Sub Show(n)
    Dim c, t
    If n = "start" Then Worksheets("Log").Range("A1").Value = "log"
    t = n & ": "
    For Each c In ActiveSheet.Range("A1:V6").Cells
        If c.Formula2 <> "" Or c.HasSpill Or Not IsEmpty(c.Value) Then
            t = t & c.Address(0, 0) & "=" & c.Text & "|" & c.Formula & "|" & c.Formula2 & "|" & c.HasFormula & c.HasArray & c.HasSpill
            If c.HasSpill Then t = t & c.SpillParent.Address(0, 0)
            t = t & "  "
        End If
    Next
    Dim g: Set g = Worksheets("Log")
    g.Cells(g.Range("A1").CurrentRegion.Rows.Count + 1, 1).Value = t
End Sub
