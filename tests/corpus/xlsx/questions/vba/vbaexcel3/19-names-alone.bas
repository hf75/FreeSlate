' Functions and tables named without parentheses or brackets, and the names of LET and LAMBDA, given in English by macros: to
' Evaluate, to Range, to formulas of cells and to defined names.
Option Explicit

Private Function Filled() As Worksheet
    Dim ws As Worksheet, i As Long, t As ListObject
    Set ws = Workbooks.Add(xlWBATWorksheet).Sheets(1)
    ws.Name = "Data"
    ws.Range("A1").Value = "k": ws.Range("B1").Value = "v"
    For i = 2 To 5
        ws.Cells(i, 1).Value = "x" & i: ws.Cells(i, 2).Value = 2 ^ (i - 2)
    Next
    Set t = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B5"), , xlYes)
    t.Name = "Sales"
    Set Filled = ws
End Function

Private Sub Gone()
    ActiveWorkbook.Close False
End Sub

' What Evaluate gives for functions named alone, by their English names.
Function Evaluated() As String
    Dim ws As Worksheet, f As Variant, v As Variant
    On Error Resume Next
    Set ws = Filled
    For Each f In Array("TYPE(SUM)", "SUM", "MAX", "LAMBDA(x,x+1)", "TYPE(LAMBDA(x,x+1))", "BYROW(Sales[v],SUM)", "REDUCE(0,Sales[v],SUM)", "SCAN(0,Sales[v],SUM)", _
        "MAP(Sales[v],ABS)", "MAP(Sales[v],LAMBDA(x,x*2))", "LET(q,3,q*2)", "LET(f,SUM,f(1,2))", "LET(f,SUM,TYPE(f))", "LAMBDA(x,x+1)(4)", "LAMBDA(f,f(1,2))(MAX)", _
        "GROUPBY(Sales[k],Sales[v],SUM,,0)", "GROUPBY(Sales[k],Sales[v],_xleta.SUM,,0)", "XLOOKUP(""x3"",Sales[k],Sales[v])", "_xlfn.XLOOKUP(""x3"",Sales[k],Sales[v])", _
        "SUM(XLOOKUP(""x3"",Sales[k],Sales[v]))", "SUMME", "TYPE(SUMME)", "Nothing_", "TYPE(Nothing_)", "ISERROR(SUM)", "SUM+1", "SUM(Sales[v])+MAX", "TRUE", "PI", "TYPE(PI)", "TODAY", "TYPE(NA)")
        v = Empty
        v = Evaluate(f): Er
        T CStr(f)
        P v: Er
    Next
    Gone
    Evaluated = Done()
End Function

' A table by its name alone.
Function Tables_Alone() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Filled
    P Evaluate("ROWS(Sales)"): Er
    P Evaluate("SUM(Sales)"): Er
    P Evaluate("COUNTA(Sales)"): Er
    P Evaluate("ISREF(Sales)"): Er
    P Evaluate("Sales").Address: Er
    P [Sales].Address: Er
    P Range("Sales").Address: Er
    P ws.Range("Sales").Rows.Count: Er
    P Range("Sales[v]").Address: Er
    P Range("Sales[]").Address: Er
    P Range("Sales[#All]").Address: Er
    P Evaluate("Sales[#Headers]").Address: Er
    P Evaluate("INDEX(Sales,2,2)").Address: Er
    P Evaluate("SUM(INDEX(Sales,,2))"): Er
    ws.Range("D1").Formula = "=ROWS(Sales)": Er: P ws.Range("D1").Value: Er: P ws.Range("D1").Formula: Er
    ws.Range("D2").Formula2 = "=SUM(Sales)": Er: P ws.Range("D2").Value: Er: P ws.Range("D2").Formula2: Er
    ws.Range("D3").FormulaR1C1 = "=COLUMNS(Sales)": Er: P ws.Range("D3").Value: Er: P ws.Range("D3").Formula: Er
    ws.Range("D4").FormulaArray = "=SUM(Sales)": Er: P ws.Range("D4").Value: Er: P ws.Range("D4").Formula: Er
    P WorksheetFunction.Sum(Range("Sales")): Er
    P Application.Sum("Sales"): Er
    Gone
    Tables_Alone = Done()
End Function

' Names for tables, for functions and for LET (Names.Add itself refuses "=Sales[v]" with error 1004, though the name takes it afterwards).
Function Names_For() As String
    Dim ws As Worksheet, n As Variant, w As Workbook
    On Error Resume Next
    Set ws = Filled: Set w = ActiveWorkbook
    For Each n In Array("whole|=Sales", "part|=Sales[v]", "inside|=ROWS(Sales)+1", "fn|=SUM", "gr|=GROUPBY(Sales[k],Sales[v],SUM,,0)", "lt|=LET(q,3,q*2)", "plus|=LAMBDA(x,x+1)", "fnlet|=LET(f,SUM,f(1,2))", "brackets|=Sales[]", "applied|=LAMBDA(f,f(Sales[v]))")
        T CStr(n)
        w.Names.Add Split(n, "|")(0), "=1": w.Names(Split(n, "|")(0)).RefersTo = Split(n, "|")(1): Er
        P w.Names(Split(n, "|")(0)).RefersTo: Er
    Next
    For Each n In Array("ROWS(whole)", "SUM(part)", "inside", "TYPE(fn)", "SUM(gr)", "lt", "plus(4)", "fnlet", "ROWS(brackets)", "BYROW(Sales[v],fn)", "applied(fn)", "applied(MAX)", "fn(1,2)")
        T CStr(n)
        P Evaluate(n): Er
        ws.Range("F1").Formula2 = "=" & n: Er: P ws.Range("F1").Value: Er: P ws.Range("F1").Formula2: Er
        ws.Range("F1:F9").Clear: Er
    Next
    P Range("whole").Address: Er
    P Evaluate("whole").Address: Er
    P Range("part").Address: Er
    P w.Names("whole").RefersToRange.Address: Er
    Gone
    Names_For = Done()
End Function

' A name of the workbook that a function has too is the name.
Function Names_Like_Functions() As String
    Dim ws As Worksheet, w As Workbook
    On Error Resume Next
    Set ws = Filled: Set w = ActiveWorkbook
    P Evaluate("TYPE(RATE)"): Er
    P Evaluate("RATE*2"): Er
    w.Names.Add "Rate", "=5": Er
    w.Names.Add "Year", "=Data!$B$5": Er
    P Evaluate("TYPE(RATE)"): Er
    P Evaluate("Rate*2"): Er
    P Evaluate("LET(x,Rate*2,x+1)"): Er
    P Evaluate("SUM(Year)"): Er
    P Evaluate("Year").Address: Er
    P Evaluate("YEAR(40000)"): Er
    ws.Range("D1").Formula2 = "=LET(x,Rate*2,x+Year)": Er: P ws.Range("D1").Value: Er: P ws.Range("D1").Formula2: Er
    ws.Range("D2").Formula2 = "=Rate*2": Er: P ws.Range("D2").Value: Er: P ws.Range("D2").Formula2: Er
    ws.Range("D3").Formula2 = "=MAP({1,2},LAMBDA(x,x*Rate))": Er: P ws.Range("D3").Value: Er: P ws.Range("D3").Formula2: Er
    ws.Range("D5").Formula2 = "=BYROW(Sales[v],Rate)": Er: P ws.Range("D5").Value: Er: P ws.Range("D5").Formula2: Er
    Gone
    Names_Like_Functions = Done()
End Function
