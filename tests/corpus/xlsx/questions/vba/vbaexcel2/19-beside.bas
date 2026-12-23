' What tables take of cells that macros write below and beside them, formulas written into their columns, and what formulas may lack.
'== Questions
Option Explicit

Private Function Table(ws As Worksheet) As ListObject
    ws.Cells.Clear
    ws.Range("B2:C4").Value = [{"a","b";1,2;3,4}]
    Set Table = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:C4"), , xlYes)
    Table.Name = "T"
End Function

Private Sub Tell(what As String, ws As Worksheet, t As ListObject)
    P what & ": " & At(t.Range) & " " & Held(ws.Range("B2:E7")): Er
    t.Unlist
End Sub

Public Function Below_And_Beside() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws): ws.Range("B5").Value = 5: Tell "Value below", ws, t
    Set t = Table(ws): ws.Range("B5:C5").Value = 5: Tell "a row below", ws, t
    Set t = Table(ws): ws.Range("B5:C6").Value = 5: Tell "two rows below", ws, t
    Set t = Table(ws): ws.Range("B5:C6").Value = [{1,2;3,4}]: Tell "an array below", ws, t
    Set t = Table(ws): ws.Range("B5:D5").Value = 5: Tell "a wider row below", ws, t
    Set t = Table(ws): ws.Range("B6").Value = 5: Tell "a row further", ws, t
    Set t = Table(ws): ws.Range("D2").Value = "x": Tell "a header beside", ws, t
    Set t = Table(ws): ws.Range("D3").Value = 5: Tell "a value beside", ws, t
    Set t = Table(ws): ws.Range("D2:D4").Value = 5: Tell "a column beside", ws, t
    Set t = Table(ws): ws.Range("D2:E2").Value = "x": Tell "two headers beside", ws, t
    Set t = Table(ws): ws.Range("B5").Formula = "=1+1": Tell "Formula below", ws, t
    Set t = Table(ws): ws.Range("B5").Value2 = 5: Tell "Value2 below", ws, t
    Set t = Table(ws): ws.Range("B5").FormulaR1C1 = "5": Tell "FormulaR1C1 below", ws, t
    Set t = Table(ws): ws.Range("C4").Copy ws.Range("C5"): Tell "Copy below", ws, t
    Set t = Table(ws): ws.Range("B5").Value = Empty: Tell "Empty below", ws, t
    Set t = Table(ws): Application.AutoCorrect.AutoExpandListRange = False: ws.Range("B5").Value = 5: Application.AutoCorrect.AutoExpandListRange = True: Tell "without expansion", ws, t
    Set t = Table(ws): t.ShowTotals = True: ws.Range("B6").Value = 5: Tell "below totals", ws, t
    Below_And_Beside = Done()
End Function

Public Function Formulas_In_Columns() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws): t.ListColumns.Add: ws.Range("D3").Formula = "=B3*2": Tell "into an empty column", ws, t
    Set t = Table(ws): ws.Range("C3").Formula = "=B3*2": Tell "over a value", ws, t
    Set t = Table(ws): t.ListColumns.Add: ws.Range("D4").Value = "=[@a]+1": Tell "a column's name", ws, t
    Set t = Table(ws): t.ListColumns.Add: ws.Range("D3").FormulaR1C1 = "=RC[-1]": Tell "FormulaR1C1", ws, t
    Set t = Table(ws): t.ListColumns.Add: ws.Range("D3").Formula2 = "=B3": Tell "Formula2", ws, t
    Set t = Table(ws): t.ListColumns.Add: t.ListColumns(3).DataBodyRange.Formula = "=SUM(T[[#This Row],[a]:[b]])": Tell "the whole column", ws, t
    Set t = Table(ws): t.ListColumns.Add: ws.Range("D3").Formula = "=B3*2": ws.Range("D3").Formula = "=B3*3": Tell "another formula", ws, t
    Set t = Table(ws): ws.Range("D3").Formula = "=[@a]": Er: Tell "beside", ws, t
    Set t = Table(ws): ws.Range("E3").Formula = "=T[@a]": P ws.Range("E3").Formula: Er: P ws.Range("E3").Formula2: Er: P ws.Range("E3").FormulaR1C1: Er: P ws.Range("E3").FormulaLocal: Er: Tell "outside", ws, t
    Formulas_In_Columns = Done()
End Function

' Formulas that are not whole, and other ways to write them.
Public Function Unfinished() As String
    Dim ws As Worksheet, i As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each i In Array("=SUM(1,2", "=(1+2", "=""a", "=1+2)", "=sum(a1:a2)", "=SUM(A1:A2)  ", "=  SUM( A1 : A2 )", "=A1:A2:A3", "=SUM(A1;A2)", "=1.5", "=1,5", "={1,2", "=IF(1,2,3,4)", "=SUM()", "=RAND(1)", "=Data!A1", "=data!a1", "='Data'!A1", "=Nowhere!A1", "=[Other.xlsx]Sheet1!A1", _
        "=TRUE()", "=true", "=+1", "=--1", "=A1B", "=A1.B2", "=1 2", "=A1 B2", "=$A1", "=A$1:B2", "=a:a", "=1:1", "=XFE1", "=A1048577", "=_xlfn.CONCAT(1,2)", "=CONCAT(1,2)", "=@A1", "=A1#", "=#REF!", "=#N/A", "=#SPILL!", "=1E3", "=1e-3", "=.5", "=5%", "=2^3", "=""a""""b""", "=N(""x"")")
        ws.Range("C5").Clear
        ws.Range("C5").Formula = i
        Note
        P i & " > " & ws.Range("C5").Formula & " | " & ws.Range("C5").Formula2 & " | " & Show(ws.Range("C5").Value): Er
    Next
    For Each i In Array("=SUM(1,2", "=@A1", "=A1#", "=@SUM(A1:A2)", "=SUM(@A1:A2)", "=A1:A2+@B1:B2", "=TAKE(A1:A9,1)")
        ws.Range("C5").Clear
        ws.Range("C5").Formula2 = i
        Note
        P "2: " & i & " > " & ws.Range("C5").Formula & " | " & ws.Range("C5").Formula2 & " | " & Show(ws.Range("C5").HasSpill): Er
    Next
    For Each i In Array("=SUMME(1;2", "=summe(a1:a2)", "=SUMME(A1,5)", "=1,5", "=1.5", "=wahr", "5 %", "1.1.24", "1/2", "=A1:A2")
        ws.Range("C5").Clear
        ws.Range("C5").FormulaLocal = i
        Note
        P "L: " & i & " > " & ws.Range("C5").Formula & " | " & ws.Range("C5").Formula2 & " | " & ws.Range("C5").NumberFormat: Er
    Next
    Unfinished = Done()
End Function
