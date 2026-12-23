' Which members tell the workbook of a change, and of what cells; which select; the formats formulas bring along; ranges that are written over.
'== ThisWorkbook
Option Explicit

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Told = Told & "change " & Target.Address(False, False) & " "
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Told = Told & "select " & Target.Address(False, False) & " "
End Sub

Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Calculated = Calculated + 1
End Sub

'== Questions
Option Explicit

Public Told As String
Public Calculated As Long

' What was told since the last time.
Private Sub W(what As String)
    P what & ": " & Told: Er
    Told = ""
End Sub

Public Function Members_And_Changes() As String
    Dim ws As Worksheet, r As Range, b As Boolean
    On Error Resume Next
    Set ws = Fresh
    Told = "": Err.Clear
    ws.Range("A1").Value = 1: W "Value"
    ws.Range("A1").Value = 1: W "the same Value"
    ws.Range("A1").Value2 = 2: W "Value2"
    ws.Range("A1:B2").Value = 3: W "Value of several"
    ws.Range("A1,C3:D4").Value = 3: W "Value of areas"
    ws.Range("A1:B2").Value = [{1,2;3,4}]: W "Value from an array"
    ws.Range("A3").Formula = "=A1": W "Formula"
    ws.Range("A3").Formula2 = "=A1:A2": W "Formula2"
    ws.Range("B4:B5").FormulaArray = "=A1:A2": W "FormulaArray"
    ws.Range("B4").FormulaR1C1 = "=R1C1": W "part of an array"
    ws.Range("C3").FormulaLocal = "=A1": W "FormulaLocal"
    ws.Range("A1").NumberFormat = "0.00": W "NumberFormat"
    ws.Range("A1").Font.Bold = True: W "Font"
    ws.Range("A1").Interior.Color = 255: W "Interior"
    ws.Range("A1").Style = "Percent": W "Style"
    ws.Range("A1").ClearFormats: W "ClearFormats"
    ws.Range("A1").ClearContents: W "ClearContents"
    ws.Range("G1:G9").ClearContents: W "ClearContents of nothing"
    ws.Range("A1").Value = Empty: W "Value = Empty"
    ws.Range("A1").Clear: W "Clear"
    ws.Range("A1:A9").Value = 5: W "Value of a column"
    ws.Range("A1").Copy ws.Range("C1:C2"): W "Copy"
    ws.Range("A1").Cut ws.Range("D1"): W "Cut"
    ws.Range("A1:C1").Merge: W "Merge"
    ws.Range("A1:C1").UnMerge: W "UnMerge"
    ws.Range("A2").Insert xlShiftDown: W "Insert"
    ws.Range("A2").Delete xlShiftUp: W "Delete"
    ws.Rows(3).Insert: W "Insert a row"
    ws.Rows(3).Delete: W "Delete a row"
    ws.Columns(3).Insert: W "Insert a column"
    ws.Range("A2:A5").FillDown: W "FillDown"
    ws.Range("A2:A3").AutoFill ws.Range("A2:A8"): W "AutoFill"
    ws.Range("A2:A8").DataSeries xlColumns, xlLinear, , 2: W "DataSeries"
    b = ws.Range("A1:A9").Replace("5", "7"): W "Replace"
    b = ws.Range("A1:A9").Replace("nothing", "7"): W "Replace nothing"
    ws.Range("A2:A8").Sort ws.Range("A2"), xlDescending: W "Sort"
    ws.Range("F1:F4").Value = "x": Told = "": ws.Range("F1:F4").RemoveDuplicates 1, xlNo: W "RemoveDuplicates"
    ws.Range("H1").Value = "a b": Told = "": ws.Range("H1").TextToColumns DataType:=xlDelimited, Space:=True: W "TextToColumns"
    ws.Range("A1").AddComment "note": W "AddComment"
    ws.Hyperlinks.Add ws.Range("K1"), "https://example.org/": W "Hyperlinks.Add"
    ws.Range("M1:N3").Value = [{"a","b";1,2;3,4}]: Told = ""
    ws.ListObjects.Add xlSrcRange, ws.Range("M1:N3"), , xlYes: W "ListObjects.Add"
    ws.ListObjects(1).ListRows.Add: W "ListRows.Add"
    ws.ListObjects(1).ListColumns.Add: W "ListColumns.Add"
    ws.ListObjects(1).ShowTotals = True: W "ShowTotals"
    ws.ListObjects(1).ListRows(1).Delete: W "ListRow.Delete"
    ws.ListObjects(1).Name = "Other": W "Name of a table"
    ws.ListObjects(1).Unlist: W "Unlist"
    ws.Rows(5).Hidden = True: W "Hidden"
    ws.Rows(5).RowHeight = 30: W "RowHeight"
    ws.Range("A1:A9").AutoFilter 1, ">3": W "AutoFilter"
    ws.AutoFilterMode = False: W "AutoFilterMode"
    ws.Name = "Other": W "Name": ws.Name = "Data"
    ThisWorkbook.Names.Add "Here", "=Data!$A$1": W "Names.Add"
    ws.Range("A1").Name = "There": W "Range.Name"
    ws.Range("P1:P3").Value = 1: ws.Range("P4").Formula = "=SUM(P1:P3)": Told = "": ws.Range("P4").GoalSeek 9, ws.Range("P1"): W "GoalSeek"
    ws.Range("A1").Value = 1: ws.Range("A1").Characters(1, 1).Text = "7": W "Characters.Text"
    ws.Range("A1").Dirty: W "Dirty": ws.Calculate: W "Calculate"
    Application.EnableEvents = False: ws.Range("A1").Value = 9: W "without events": Application.EnableEvents = True
    ws.Range("R1:S6").Value = [{"g","v";"a",1;"a",2;"b",3;"b",4;"c",5}]: Told = "": ws.Range("R1:S6").Subtotal 1, xlSum, Array(2): W "Subtotal"
    ws.Range("R1:S10").RemoveSubtotal: W "RemoveSubtotal"
    ws.Range("U1:U2").Formula = "=1": Told = "": ws.Range("U1:U2").Value = ws.Range("U1:U2").Value: W "Value = Value"
    Members_And_Changes = Done()
End Function

Public Function Members_And_Selections() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Told = "": Err.Clear
    ws.Range("B2").Select: W "Select"
    ws.Range("B2").Select: W "Select the same"
    ws.Range("B2:C3").Select: W "Select several"
    ws.Range("C3").Activate: W "Activate within"
    ws.Range("E5").Activate: W "Activate outside"
    ws.Range("A1,C3").Select: W "Select areas"
    Application.Goto ws.Range("F6"): W "Goto"
    ws.Range("F6").Show: W "Show"
    ws.Rows(2).Insert: W "Insert": P Selection.Address: Er
    ws.Rows(2).Delete: W "Delete": P Selection.Address: Er
    ws.Range("F6").Delete: W "Delete the selected": P Selection.Address: Er
    ws.Range("A1:A3").Merge: W "Merge": ws.Range("A2").Select: W "Select in a merged one"
    ws.Range("B1:C1").Copy ws.Range("E1"): W "Copy": P Selection.Address: Er
    ws.Range("A9").End(xlUp).Select: W "End"
    ThisWorkbook.Worksheets("Sheet1").Activate: W "another sheet": ws.Activate: W "back"
    ws.Range("A9").AddComment "x": W "AddComment": P Selection.Address: Er
    Members_And_Selections = Done()
End Function

' Formulas that bring a format, by the member that writes them.
Public Function Formats_Of_Formulas() As String
    Dim ws As Worksheet, i As Long, t As Variant
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = #1/2/2003#: ws.Range("A2").Value = 5: ws.Range("A2").NumberFormat = "0.00": ws.Range("A3").Value = "5%": ws.Range("A4").Value = CCur(5)
    t = Array("=TODAY()", "=NOW()", "=A1", "=A1+1", "=A1-A1", "=A2", "=A3", "=A4", "=SUM(A2:A3)", "=TIME(1,2,3)", "=DATE(2003,1,2)", "=A3*A2", "=IF(TRUE,A1)", "=HYPERLINK(""https://example.org/"")", "=PMT(0.1,2,3)", "=ROW(A1)")
    For i = 0 To UBound(t)
        ws.Range("C1:J1").Clear
        ws.Range("C1").Value = t(i)
        ws.Range("D1").Formula = t(i)
        ws.Range("E1").Formula2 = t(i)
        ws.Range("F1").FormulaR1C1 = "=R1C1"
        ws.Range("G1").FormulaArray = t(i)
        ws.Range("H1").Value2 = t(i)
        ws.Range("I1:I2").Formula = t(i)
        ws.Range("J1").NumberFormat = "0.0": ws.Range("J1").Formula = t(i)
        P t(i) & " | " & ws.Range("C1").NumberFormat & " | " & ws.Range("D1").NumberFormat & " | " & ws.Range("E1").NumberFormat & " | " & ws.Range("F1").NumberFormat & " | " & ws.Range("G1").NumberFormat & " | " & ws.Range("H1").NumberFormat & " | " & ws.Range("I2").NumberFormat & " | " & ws.Range("J1").NumberFormat & " | " & ws.Range("D1").Style.Name: Er
    Next
    ws.Range("L1:L2").Value = Array("=A1", "=A1"): P ws.Range("L1").NumberFormat: Er
    ws.Range("L3").Value = 5: ws.Range("L3").Font.Bold = True: ws.Range("L3").Formula = "=A1": P ws.Range("L3").NumberFormat: Er: P ws.Range("L3").Font.Bold: Er
    Formats_Of_Formulas = Done()
End Function

' Ranges a macro holds while their cells are moved and written over.
Public Function Held_Ranges() As String
    Dim ws As Worksheet, r As Range, s As Range, t As Range, u As Range
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("B2").Value = 2
    Set r = ws.Range("B2"): Set s = ws.Range("A1:C3"): Set t = ws.Range("B2:B9"): Set u = ws.Range("A1,E5")
    ws.Range("A1").Cut ws.Range("B2")
    P r.Address: Er: P s.Address: Er: P t.Address: Er: P u.Address: Er
    ws.Range("E5").Cut ThisWorkbook.Worksheets("Sheet1").Range("G7")
    P u.Address: Er: P u.Areas.Count: Er: P u.Areas(1).Parent.Name: Er
    Set r = ws.Range("A1:A10"): ws.Range("A3").Delete xlShiftUp: P r.Address: Er
    ws.Range("A3").Insert xlShiftDown: P r.Address: Er
    Set r = ws.Range("A1:B10"): ws.Range("A3").Insert xlShiftDown: P r.Address: Er: ws.Range("A3:B3").Insert xlShiftDown: P r.Address: Er
    Set r = ws.Range("D1:D3,F1:F3"): ws.Columns(4).Delete: P r.Address: Er: P r.Areas.Count: Er: ws.Columns(5).Delete: P r.Address: Er
    Set r = ws.Range("A1048576"): ws.Range("A1").Insert xlShiftDown: P r.Address: Er
    Set r = ws.Rows(5): ws.Rows(2).Insert: P r.Address: Er: P r.Count: Er
    Set r = ws.Range("C3").EntireColumn: ws.Columns(1).Insert: P r.Address: Er: P r.Count: Er
    Set r = ws.Range("H1:H3"): ws.Range("H1:H9").Value = 1: ws.Range("H1:H9").Sort ws.Range("H1"): P r.Address: Er
    Set r = ws.Range("J1"): ws.Name = "Changed": P r.Parent.Name: Er: P r.Worksheet.Name: Er: ws.Name = "Data"
    Held_Ranges = Done()
End Function
