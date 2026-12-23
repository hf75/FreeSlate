' Which cells a member means: Range, Cells, Item, Rows, Columns, Offset, Resize, areas, addresses.
'== Questions
Option Explicit

Public Function Range_Texts() As String
    Dim ws As Worksheet, one As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set one = ThisWorkbook.Worksheets("Sheet1")
    P ws.Range("B2").Address: Er
    P ws.Range("b2:c3").Address: Er
    P ws.Range("C3:B2").Address: Er
    P ws.Range("$A$1").Address: Er
    P ws.Range("$B$3:A1").Address: Er
    P ws.Range("B2:C3,E5").Address: Er
    P ws.Range("B2:C3,E5").Areas.Count: Er
    P ws.Range("E5,B2:C3").Address: Er
    P ws.Range(" B2 ").Address: Er
    P ws.Range("B2 : C3").Address: Er
    P ws.Range("A1:C3 B2:D4").Address: Er
    P ws.Range("A1:B2 D4:E5").Address: Er
    P ws.Range("A:B").Address: Er
    P ws.Range("B:A").Address: Er
    P ws.Range("A").Address: Er
    P ws.Range("1:3").Address: Er
    P ws.Range("3").Address: Er
    P ws.Range("A1:B").Address: Er
    P ws.Range("A1:3").Address: Er
    P ws.Range("R1C1").Address: Er
    P ws.Range("R2C3:R4C5").Address: Er
    P ws.Range("Data!A1").Address: Er
    P ws.Range("Sheet1!A1").Address: Er
    P ws.Range("Sheet1!A1").Worksheet.Name: Er
    P one.Range("Data!A1").Worksheet.Name: Er
    P ws.Range("").Address: Er
    P ws.Range("A1048576").Address: Er
    P ws.Range("A1048577").Address: Er
    P ws.Range("XFD1").Address: Er
    P ws.Range("XFE1").Address: Er
    P ws.Range("A1;B2").Address: Er
    P ws.Range("A1,A1").Address: Er
    P ws.Range("A1:A3,A2:A4").Count: Er
    P ws.Range("A1:B2:D4").Address: Er
    P ws.Range("=A1").Address: Er
    P ws.Range("A1+1").Address: Er
    P ws.Range("(A1:B2,C3)").Address: Er
    P ws.Range("OFFSET(A1,1,1)").Address: Er
    P ws.Range("A0").Address: Er
    P ws.Range("A01").Address: Er
    P ws.Range("A1,").Address: Er
    P ws.Range(5).Address: Er
    P ws.Range(Empty).Address: Er
    P ws.Range(ws.Range("B2")).Address: Er
    Range_Texts = Done()
End Function

Public Function Range_Two() As String
    Dim ws As Worksheet, one As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set one = ThisWorkbook.Worksheets("Sheet1")
    P ws.Range("A1", "C3").Address: Er
    P ws.Range("C3", "A1").Address: Er
    P ws.Range("C1", "A3").Address: Er
    P ws.Range("A1:B2", "D4:E5").Address: Er
    P ws.Range("A1", "A1").Address: Er
    P ws.Range(ws.Range("A1"), "C3").Address: Er
    P ws.Range("B2", ws.Range("C3")).Address: Er
    P ws.Range(ws.Cells(1, 1), ws.Cells(2, 3)).Address: Er
    P ws.Range(Cells(2, 2), Cells(3, 3)).Address: Er
    P ws.Range(one.Cells(1, 1), one.Cells(2, 3)).Address: Er
    P ws.Range(ws.Cells(1, 1), one.Cells(2, 3)).Address: Er
    P one.Range(Cells(1, 1), Cells(2, 3)).Address: Er
    P ws.Range("A1", 5).Address: Er
    P ws.Range("A1", "").Address: Er
    P ws.Range("A1,C3", "E5").Address: Er
    P ws.Range("A1", "B2,E5").Address: Er
    P ws.Range("A:A", "C:C").Address: Er
    P ws.Range("2:2", "4:4").Address: Er
    P ws.Range("B:B", "3:3").Address: Er
    P ws.Range("A1", "Sheet1!B2").Address: Er
    P ws.Range(ws.Rows(1), ws.Rows(3)).Address: Er
    P ws.Range(ws.Columns(2), ws.Range("D4")).Address: Er
    P ws.Range(ws.Range("A1:A3,C5"), ws.Range("E2")).Address: Er
    Range_Two = Done()
End Function

Public Function Range_InRange() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:D4")
    P r.Range("A1").Address: Er
    P r.Range("B2").Address: Er
    P r.Range("$B$2").Address: Er
    P r.Range("A1:B2").Address: Er
    P r.Range("E5").Address: Er
    P r.Range("A1:C1,A3").Address: Er
    P r.Range("A1", "B2").Address: Er
    P r.Range("A:A").Address: Er
    P r.Range("1:1").Address: Er
    P r.Range("XFD1").Address: Er
    P r.Range("A1048576").Address: Er
    P r.Range(ws.Range("A1"), ws.Range("B2")).Address: Er
    P r.Range(ws.Range("C3")).Address: Er
    P r.Range(ws.Range("C3"), "D5").Address: Er
    P r.Range(r.Cells(1, 1), r.Cells(2, 2)).Address: Er
    P r.Range("Data!A1").Address: Er
    P r.Range("Sheet1!A1").Address: Er
    P ws.Range("A1:B2,D4:E5").Range("B2").Address: Er
    P ws.Range("C:C").Range("A1").Address: Er
    P ws.Range("C:C").Range("B5:C6").Address: Er
    P ws.Range("B2").Range("B2").Range("B2").Address: Er
    Range_InRange = Done()
End Function

Public Function Range_Names() As String
    Dim ws As Worksheet, one As Worksheet, wb As Workbook
    On Error Resume Next
    Set ws = Fresh: Set one = ThisWorkbook.Worksheets("Sheet1"): Set wb = ThisWorkbook
    wb.Names.Add "Total", "=Data!$A$1:$B$2"
    wb.Names.Add "Else_", "=Sheet1!$C$3"
    wb.Names.Add "Number_", "=5"
    wb.Names.Add "Moving", "=OFFSET(Data!$A$1,1,1,2,2)"
    wb.Names.Add "Several", "=Data!$A$1,Data!$C$3:$D$4"
    ws.Names.Add "Own", "=Data!$F$6"
    one.Names.Add "Own1", "=Sheet1!$G$7"
    P ws.Range("Total").Address: Er
    P ws.Range("total").Address: Er
    P Range("Total").Address: Er
    P one.Range("Total").Address: Er
    P ws.Range("Else_").Address: Er
    P one.Range("Else_").Address: Er
    P Range("Else_").Address: Er
    P Range("Else_").Worksheet.Name: Er
    P ws.Range("Number_").Address: Er
    P ws.Range("Moving").Address: Er
    P ws.Range("Several").Address: Er
    P ws.Range("Own").Address: Er
    P ws.Range("Data!Own").Address: Er
    P one.Range("Own").Address: Er
    P Range("Data!Own").Address: Er
    P Range("Sheet1!Own1").Address: Er
    P Range("Own1").Address: Er
    P ws.Range("Total,E5").Address: Er
    P ws.Range("Total Data!B2:C3").Address: Er
    P ws.Range("Total", "D4").Address: Er
    P ws.Range("Total").Range("B2").Address: Er
    P ws.Range("C3").Range("Total").Address: Er
    P ws.Range("Missing").Address: Er
    P ws.Range("Total").Name.Name: Er
    P ws.Range("A1:B2").Name.Name: Er
    P ws.Range("A1").Name.Name: Er
    P ws.Range("F6").Name.Name: Er
    P TypeName(ws.Range("A1:B2").Name): Er
    ws.Range("H1:H3").Name = "Given"
    P ws.Range("Given").Address: Er
    P wb.Names("Given").RefersTo: Er
    ws.Range("H1").Name = "Bad name"
    ws.Range("H1").Name = "A1"
    P wb.Names.Count: Er
    wb.Names("Total").Delete: wb.Names("Else_").Delete: wb.Names("Number_").Delete: wb.Names("Moving").Delete
    wb.Names("Several").Delete: wb.Names("Given").Delete: ws.Names("Own").Delete: one.Names("Own1").Delete
    P wb.Names.Count: Er
    Range_Names = Done()
End Function

Public Function Cells_Of_Sheet() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    P ws.Cells.Address: Er
    P ws.Cells.Count: Er
    P ws.Cells.CountLarge: Er
    P ws.Cells(1).Address: Er
    P ws.Cells(16384).Address: Er
    P ws.Cells(16385).Address: Er
    P ws.Cells(5, 2).Address: Er
    P ws.Cells(5, "C").Address: Er
    P ws.Cells(5, "aa").Address: Er
    P ws.Cells("5", 2).Address: Er
    P ws.Cells("5", "2").Address: Er
    P ws.Cells(5.5, 2.5).Address: Er
    P ws.Cells(4.5, 1.5).Address: Er
    P ws.Cells(1048576, 16384).Address: Er
    P ws.Cells(1048577, 1).Address: Er
    P ws.Cells(1, 16385).Address: Er
    P ws.Cells(0, 1).Address: Er
    P ws.Cells(1, 0).Address: Er
    P ws.Cells(-1, 1).Address: Er
    P ws.Cells(1, "B3").Address: Er
    P ws.Cells(1, "XFE").Address: Er
    P ws.Cells("B2").Address: Er
    P ws.Cells("C", 2).Address: Er
    P ws.Cells(1, "").Address: Er
    P ws.Cells(Empty, 1).Address: Er
    P ws.Cells(1, True).Address: Er
    P ws.Cells(ws.Range("A1"), 1).Address: Er
    ws.Range("A1").Value = 3
    P ws.Cells(ws.Range("A1"), 1).Address: Er
    P ws.Cells(ws.Range("A1"), ws.Range("A1")).Address: Er
    P ws.Cells(1&, 2&).Address: Er
    P ws.Cells(1#, 2@).Address: Er
    P ws.Cells.Item(2, 3).Address: Er
    P ws.Cells.Item(3).Address: Er
    P Cells(2, 3).Address: Er
    P Cells(2, 3).Worksheet.Name: Er
    P ws.Cells(, 3).Address: Er
    P ws.Cells(17179869184#).Address: Er
    P ws.Cells(17179869185#).Address: Er
    Cells_Of_Sheet = Done()
End Function

Public Function Cells_Of_Range() As String
    Dim ws As Worksheet, r As Range, m As Range, i As Long
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D5"): Set m = ws.Range("B3:C4,F6:H8")
    For i = -4 To 12
        P r.Cells(i).Address: Er
    Next
    P r.Cells(1, 1).Address: Er
    P r.Cells(0, 0).Address: Er
    P r.Cells(-1, 0).Address: Er
    P r.Cells(-2, 1).Address: Er
    P r.Cells(1, -1).Address: Er
    P r.Cells(10, 10).Address: Er
    P r(2, 2).Address: Er
    P r(2).Address: Er
    P r.Item(2, "B").Address: Er
    P r.Item(2, "D").Address: Er
    P r.Item(2).Address: Er
    P r.Cells(1, 1).Cells(2, 2).Address: Er
    P r.Cells.Address: Er
    P r.Cells.Count: Er
    P m.Cells(1).Address: Er
    P m.Cells(4).Address: Er
    P m.Cells(5).Address: Er
    P m(7).Address: Er
    P m.Cells(2, 5).Address: Er
    P m.Cells.Count: Er
    P m.Count: Er
    P m.CountLarge: Er
    P m.Row: Er
    P m.Column: Er
    P m.Rows.Count: Er
    P m.Columns.Count: Er
    P m.Areas(2)(1).Address: Er
    P ws.Range("F6,B3").Row: Er
    P ws.Range("F6,B3").Cells(1).Address: Er
    P ws.Range("F6,B3").Cells(2).Address: Er
    P r.Cells.Item(5).Address: Er
    P r.Item(1.5).Address: Er
    P r.Item("2").Address: Er
    P r.Item("B").Address: Er
    P r.Item("A1").Address: Er
    P r.Item(1, 2.5).Address: Er
    P r.Item(True).Address: Er
    Cells_Of_Range = Done()
End Function

Public Function Rows_And_Columns() As String
    Dim ws As Worksheet, r As Range, m As Range, c As Range, s As String
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D6"): Set m = ws.Range("B3:C4,F6:H9")
    P ws.Rows.Count: Er
    P ws.Columns.Count: Er
    P ws.Rows.Address: Er
    P ws.Columns.Address: Er
    P ws.Rows(2).Address: Er
    P ws.Rows("2").Address: Er
    P ws.Rows("2:4").Address: Er
    P ws.Rows("4:2").Address: Er
    P ws.Rows("2:4,6:7").Address: Er
    P ws.Rows("A").Address: Er
    P ws.Rows(0).Address: Er
    P ws.Rows(1048577).Address: Er
    P ws.Rows(2.5).Address: Er
    P ws.Columns(2).Address: Er
    P ws.Columns("B").Address: Er
    P ws.Columns("b:D").Address: Er
    P ws.Columns("D:B").Address: Er
    P ws.Columns("B:C,E:F").Address: Er
    P ws.Columns("2").Address: Er
    P ws.Columns("2:3").Address: Er
    P ws.Columns("XFE").Address: Er
    P ws.Columns(0).Address: Er
    P r.Rows.Count: Er
    P r.Rows.Address: Er
    P r.Rows(2).Address: Er
    P r.Rows(9).Address: Er
    P r.Rows(0).Address: Er
    P r.Rows("2:3").Address: Er
    P r.Rows("2").Address: Er
    P r.Columns.Count: Er
    P r.Columns(2).Address: Er
    P r.Columns("B").Address: Er
    P r.Columns("B:C").Address: Er
    P r.Columns(5).Address: Er
    P r.Columns(0).Address: Er
    P r.Rows.Item(2).Address: Er
    P r.Rows(2, 1).Address: Er
    P r.Columns.Item(2).Address: Er
    P r.Rows(2).Cells(2).Address: Er
    P r.Rows(2)(2).Address: Er
    P r.Columns(2)(2).Address: Er
    P r.Columns(2).Cells(2).Address: Er
    P r.Rows(2).Rows(1).Address: Er
    P r.Rows(2).Columns(1).Address: Er
    P m.Rows.Count: Er
    P m.Columns.Count: Er
    P m.Rows.Address: Er
    P m.Rows(3).Address: Er
    P m.Columns(2).Address: Er
    P r.EntireRow.Address: Er
    P r.EntireColumn.Address: Er
    P m.EntireRow.Address: Er
    P m.EntireColumn.Address: Er
    P ws.Range("A1,A1").EntireRow.Address: Er
    P ws.Range("A1,C1").EntireRow.Address: Er
    P ws.Range("A1:B2,B5").EntireColumn.Address: Er
    P r.EntireRow.Cells(2).Address: Er
    P r.EntireRow(2).Address: Er
    P r.EntireColumn(2).Address: Er
    P r.EntireRow.Columns.Count: Er
    P r.EntireRow.Rows.Count: Er
    For Each c In r.Rows: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In r.Columns: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In m: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In m.Rows: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In m.Columns: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In r.EntireRow: s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In r.Rows(2): s = s & At(c) & " ": Next
    P s: Er: s = ""
    For Each c In r.Rows(2).Cells: s = s & At(c) & " ": Next
    P s: Er
    Rows_And_Columns = Done()
End Function

' What Count counts: cells, rows or columns, by where the range came from.
Public Function Counts() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D6")
    P r.Count: Er
    P r.Rows.Count: Er
    P r.Rows(1).Count: Er
    P r.Rows("1:2").Count: Er
    P r.Columns(1).Count: Er
    P r.Rows.Cells.Count: Er
    P r.Rows(1).Cells.Count: Er
    P r.EntireRow.Count: Er
    P r.EntireColumn.Count: Er
    P ws.Rows(1).Count: Er
    P ws.Rows("1:3").Count: Er
    P ws.Range("1:3").Count: Er
    P ws.Range("1:1").Count: Er
    P ws.Columns("A:C").Count: Er
    P ws.Range("A:C").Count: Er
    P r.Rows.Offset(1).Count: Er
    P r.Rows.Resize(2).Count: Er
    P r.Rows.CurrentRegion.Count: Er
    P r.Rows.Rows.Count: Er
    P r.Rows.Columns.Count: Er
    P r.Rows.CountLarge: Er
    P r.Rows.Areas(1).Count: Er
    P Union(r.Rows(1), r.Rows(3)).Count: Er
    P Intersect(r.Rows, ws.Range("C:C")).Count: Er
    P ws.Range(r.Rows.Address).Count: Er
    P r.Rows.End(xlDown).Count: Er
    P ws.Range("A1:XFD1048576").Count: Er
    P ws.Range("A1:XFD1048576").CountLarge: Er
    P ws.Range("A:XFA").CountLarge: Er
    P ws.Range("1:131071").Count: Er
    P ws.Range("1:131072").Count: Er
    r.Rows(2).Select
    P Selection.Count: Er
    P TypeName(Selection): Er
    Counts = Done()
End Function

Public Function Offsets() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D5")
    P r.Offset(1, 1).Address: Er
    P r.Offset(1).Address: Er
    P r.Offset(, 1).Address: Er
    P r.Offset().Address: Er
    P r.Offset.Address: Er
    P r.Offset(-2, -1).Address: Er
    P r.Offset(-3, 0).Address: Er
    P r.Offset(0, -2).Address: Er
    P r.Offset(1048571, 0).Address: Er
    P r.Offset(1048572, 0).Address: Er
    P r.Offset(0, 16380).Address: Er
    P r.Offset(0, 16381).Address: Er
    P r.Offset(0.5, 1.5).Address: Er
    P r.Offset("1", "2").Address: Er
    P r.Offset("a", 1).Address: Er
    P r.Offset(1, "B").Address: Er
    P r.Offset(True).Address: Er
    P r.Offset(RowOffset:=2).Address: Er
    P r.Offset(ColumnOffset:=2, RowOffset:=1).Address: Er
    P ws.Range("A1:B2,D4").Offset(1, 2).Address: Er
    P ws.Range("A1:B2,D4").Offset(-1, 0).Address: Er
    P ws.Range("A:B").Offset(0, 1).Address: Er
    P ws.Range("A:B").Offset(1, 0).Address: Er
    P ws.Range("2:3").Offset(1).Address: Er
    P r.Offset(1)(1).Address: Er
    P r.Offset(1, 1)(2, 2).Address: Er
    ws.Range("B3:C4").Merge
    P ws.Range("B3").Offset(1, 0).Address: Er
    P ws.Range("B3").Offset(0, 1).Address: Er
    P ws.Range("B3:C4").Offset(1, 0).Address: Er
    P ws.Range("A1").Offset(2, 1).Address: Er
    Offsets = Done()
End Function

Public Function Resizes() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D5")
    P r.Resize(1, 1).Address: Er
    P r.Resize(2).Address: Er
    P r.Resize(, 2).Address: Er
    P r.Resize().Address: Er
    P r.Resize(5, 7).Address: Er
    P r.Resize(0).Address: Er
    P r.Resize(-1, 2).Address: Er
    P r.Resize(, 0).Address: Er
    P r.Resize(1048574).Address: Er
    P r.Resize(1048575).Address: Er
    P r.Resize(, 16383).Address: Er
    P r.Resize(, 16384).Address: Er
    P r.Resize(1.5, 2.5).Address: Er
    P r.Resize("2", "3").Address: Er
    P r.Resize(ColumnSize:=1).Address: Er
    P ws.Range("A1:B2,D4:F6").Resize(1, 1).Address: Er
    P ws.Range("A1:B2,D4:F6").Resize(3).Address: Er
    P ws.Range("A:B").Resize(3).Address: Er
    P ws.Range("2:3").Resize(, 2).Address: Er
    P ws.Rows(2).Resize(2).Address: Er
    P ws.Rows(2).Resize(2).Count: Er
    P r.Resize(r.Rows.Count - 1).Address: Er
    P r.Offset(1).Resize(r.Rows.Count - 1).Address: Er
    Resizes = Done()
End Function

Public Function Addresses() As String
    Dim ws As Worksheet, r As Range, n As String, odd As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D5"): n = ThisWorkbook.Name
    P r.Address: Er
    P r.Address(): Er
    P r.Address(False, False): Er
    P r.Address(True, False): Er
    P r.Address(False, True): Er
    P r.Address(0, 0): Er
    P r.Address(1): Er
    P r.Address(, 0): Er
    P r.Address(RowAbsolute:=False): Er
    P r.Address(ColumnAbsolute:=False): Er
    P r.Address(ReferenceStyle:=xlR1C1): Er
    P r.Address(, , xlR1C1): Er
    P r.Address(False, False, xlR1C1): Er
    P r.Address(False, True, xlR1C1): Er
    P r.Address(True, False, xlR1C1): Er
    P r.Address(False, False, xlR1C1, , ws.Range("B3")): Er
    P r.Address(False, False, xlR1C1, RelativeTo:=ws.Range("C4:F6")): Er
    P r.Address(False, False, xlR1C1, RelativeTo:=ws.Range("A1")): Er
    P r.Address(False, False, xlA1, RelativeTo:=ws.Range("C4")): Er
    P Replace(r.Address(External:=True), n, "Book"): Er
    P Replace(r.Address(False, False, External:=True), n, "Book"): Er
    P Replace(r.Address(, , xlR1C1, True), n, "Book"): Er
    P r.Address(, , 5): Er
    P r.Address("a"): Er
    P ws.Range("A1").Address: Er
    P ws.Range("A1").Address(False, False, xlR1C1): Er
    P ws.Range("A1:A1").Address: Er
    P ws.Range("2:4").Address: Er
    P ws.Range("2:4").Address(False): Er
    P ws.Range("2:4").Address(True, False): Er
    P ws.Range("2:2").Address: Er
    P ws.Range("2:4").Address(, , xlR1C1): Er
    P ws.Range("2:2").Address(, , xlR1C1): Er
    P ws.Range("2:4").Address(False, False, xlR1C1): Er
    P ws.Range("C:D").Address: Er
    P ws.Range("C:D").Address(, False): Er
    P ws.Range("C:C").Address: Er
    P ws.Range("C:D").Address(, , xlR1C1): Er
    P ws.Range("C:C").Address(, , xlR1C1): Er
    P ws.Range("C:D").Address(False, False, xlR1C1): Er
    P ws.Range("A2:XFD4").Address: Er
    P ws.Range("C1:D1048576").Address: Er
    P ws.Cells.Address(False, False): Er
    P ws.Cells.Address(, , xlR1C1): Er
    P ws.Range("A1:B2,D4,F:F").Address: Er
    P ws.Range("A1:B2,D4,F:F").Address(False, False): Er
    P ws.Range("A1:B2,D4,F:F").Address(, , xlR1C1): Er
    P Replace(ws.Range("A1:B2,D4").Address(External:=True), n, "Book"): Er
    P r.AddressLocal: Er
    P r.AddressLocal(False, False): Er
    P r.AddressLocal(, , xlR1C1): Er
    P r.AddressLocal(False, False, xlR1C1): Er
    P ws.Range("2:4").AddressLocal(, , xlR1C1): Er
    P ws.Range("A1:B2,D4").AddressLocal: Er
    P ws.Range("A1:B2,D4").AddressLocal(, , xlR1C1): Er
    P r.Cells(1, 1).Address(False, False): Er
    ws.Name = "My sheet"
    P Replace(r.Address(External:=True), n, "Book"): Er
    ws.Name = "O'Hara"
    P Replace(r.Address(External:=True), n, "Book"): Er
    ws.Name = "Data"
    Addresses = Done()
End Function

' Addresses with many areas: how long one may be.
Public Function Long_Addresses() As String
    Dim ws As Worksheet, r As Range, i As Long, s As String
    On Error Resume Next
    Set ws = Fresh
    Set r = ws.Range("A1")
    For i = 3 To 101 Step 2
        Set r = Union(r, ws.Cells(i, 1))
    Next
    P r.Areas.Count: Er
    P Len(r.Address): Er
    P Right$(r.Address, 20): Er
    P Len(r.Address(False, False)): Er
    P Right$(r.Address(False, False), 20): Er
    s = "A1"
    For i = 3 To 101 Step 2
        s = s & ",A" & i
        If Len(s) > 245 Then P Len(s) & " " & ws.Range(s).Areas.Count: Er
        If Len(s) > 262 Then Exit For
    Next
    Long_Addresses = Done()
End Function

Public Function Unions() As String
    Dim ws As Worksheet, one As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set one = ThisWorkbook.Worksheets("Sheet1")
    P Union(ws.Range("A1"), ws.Range("A2")).Address: Er
    P Union(ws.Range("A1"), ws.Range("B1")).Address: Er
    P Union(ws.Range("A1"), ws.Range("B2")).Address: Er
    P Union(ws.Range("A2"), ws.Range("A1")).Address: Er
    P Union(ws.Range("B2"), ws.Range("A1")).Address: Er
    P Union(ws.Range("A1:B2"), ws.Range("B2:C3")).Address: Er
    P Union(ws.Range("A1:C3"), ws.Range("B2")).Address: Er
    P Union(ws.Range("B2"), ws.Range("A1:C3")).Address: Er
    P Union(ws.Range("A1"), ws.Range("A1")).Address: Er
    P Union(ws.Range("A1"), ws.Range("A3"), ws.Range("A2")).Address: Er
    P Union(ws.Range("A1:B1"), ws.Range("A2")).Address: Er
    P Union(ws.Range("A1:B1"), ws.Range("A2"), ws.Range("B2")).Address: Er
    P Union(ws.Range("A1,C3"), ws.Range("B2")).Address: Er
    P Union(ws.Range("A1:A5"), ws.Range("A3:A9")).Address: Er
    P Union(ws.Range("A1:C3"), ws.Range("C1:E3")).Address: Er
    P Union(ws.Range("A1:C3"), ws.Range("C1:E4")).Address: Er
    P Union(ws.Rows(1), ws.Rows(2)).Address: Er
    P Union(ws.Rows(1), ws.Columns(1)).Address: Er
    P Union(ws.Range("A1"), one.Range("A2")).Address: Er
    P Union(ws.Range("A1"), Nothing).Address: Er
    P Union(ws.Range("A1:A3"), ws.Range("C1:C3"), ws.Range("B1:B3")).Address: Er
    P Union(ws.Range("A1:A3"), ws.Range("B1:B2")).Address: Er
    P Union(ws.Range("A1:B2"), ws.Range("A4:B5"), ws.Range("A3:B3")).Address: Er
    P Union(ws.Range("D4"), ws.Range("A1"), ws.Range("D5")).Address: Er
    P Union(ws.Range("A1:A2"), ws.Range("A1:A2,C1")).Address: Er
    P Union(ws.Range("A1:D4"), ws.Range("B2:C3"), ws.Range("F1")).Address: Er
    P Intersect(ws.Range("A1:C3"), ws.Range("B2:D4")).Address: Er
    P Intersect(ws.Range("A1:C3"), ws.Range("D4")) Is Nothing: Er
    P Intersect(ws.Range("A1:C3,E1:F9"), ws.Range("B2:E4")).Address: Er
    P Intersect(ws.Range("B2:E4"), ws.Range("A1:C3,E1:F9")).Address: Er
    P Intersect(ws.Range("A1:C3,B2:D4"), ws.Range("B2:C3")).Address: Er
    P Intersect(ws.Range("A1:C3"), ws.Range("B:B"), ws.Range("2:2")).Address: Er
    P Intersect(ws.Range("A1"), one.Range("A1")) Is Nothing: Er
    P Intersect(ws.Range("A1:C3,A5:C7"), ws.Range("B1:B9,C1:C9")).Address: Er
    Unions = Done()
End Function

Public Function Areas_() As String
    Dim ws As Worksheet, r As Range, a As Range, s As String
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1:B2,D4,F1:F3")
    P r.Areas.Count: Er
    P r.Areas(1).Address: Er
    P r.Areas(3).Address: Er
    P r.Areas(4).Address: Er
    P r.Areas(0).Address: Er
    P r.Areas.Item(2).Address: Er
    P r.Areas("2").Address: Er
    P ws.Range("A1").Areas.Count: Er
    P ws.Range("A1").Areas(1).Address: Er
    For Each a In r.Areas: s = s & At(a) & " ": Next
    P s: Er
    P TypeName(r.Areas): Er
    P TypeName(r.Areas.Parent): Er
    P r.Areas(2).Areas.Count: Er
    P r.Areas.Creator: Er
    P r.Areas.Application Is Application: Er
    Areas_ = Done()
End Function

Public Function Next_And_Previous() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B3:D5")
    P r.Next.Address: Er
    P r.Previous.Address: Er
    P ws.Range("A1").Previous.Address: Er
    P ws.Range("XFD1").Next.Address: Er
    P ws.Range("A5").Previous.Address: Er
    P ws.Range("A:A").Next.Address: Er
    P ws.Range("5:5").Next.Address: Er
    P r.Parent.Name: Er
    P r.Worksheet.Name: Er
    P r.Creator: Er
    P r.Row: Er
    P r.Column: Er
    P TypeName(r.Application): Er
    P r.Cells(1).Parent Is ws: Er
    P (r Is r): Er
    P (ws.Range("A1") Is ws.Range("A1")): Er
    P (r.Parent Is ws.Range("A1").Parent): Er
    ws.Protect
    ws.Range("C3,E3,B4").Locked = False
    ws.Unprotect
    ws.Range("C3,E3,B4").Locked = False
    ws.Protect
    P ws.Range("A1").Next.Address: Er
    P ws.Range("C3").Next.Address: Er
    P ws.Range("E3").Next.Address: Er
    P ws.Range("B4").Next.Address: Er
    P ws.Range("A1").Previous.Address: Er
    P ws.Range("D4").Previous.Address: Er
    ws.Unprotect
    Next_And_Previous = Done()
End Function

Public Function Positions() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("C3:D5")
    P r.Left: Er
    P r.Top: Er
    P r.Width: Er
    P r.Height: Er
    P ws.Range("A1").Left: Er
    P ws.Range("A1").Width: Er
    P ws.Range("A1").Height: Er
    ws.Columns(1).ColumnWidth = 20
    ws.Rows(1).RowHeight = 30
    P r.Left: Er
    P r.Top: Er
    ws.Columns(4).Hidden = True
    P r.Width: Er
    P ws.Range("D1").Width: Er
    P ws.Range("A1:B2,D4").Width: Er
    P ws.Range("A1:B2,D4").Height: Er
    P ws.Range("A:A").Height: Er
    P ws.Range("1:1").Width: Er
    P r.ColumnWidth: Er
    P r.RowHeight: Er
    P ws.Range("A1").ColumnWidth: Er
    P ws.Range("A1:B1").ColumnWidth: Er
    P ws.Range("A1:A2").RowHeight: Er
    P ws.Range("A2:A3").RowHeight: Er
    P ws.Range("D1").ColumnWidth: Er
    P ws.StandardWidth: Er
    P ws.StandardHeight: Er
    Positions = Done()
End Function
