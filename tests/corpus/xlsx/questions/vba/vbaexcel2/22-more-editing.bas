' What was left open about changing cells: the formats inserted lines take, several areas in one row, whole rows and columns copied, texts completed,
' filled by example and broken into lines, unfinished formulas.
Option Explicit

Private Sub Looks(ws As Worksheet)
    ws.Cells.Clear
    ws.Range("A1:C4").Value = 1
    ws.Rows(1).RowHeight = 20: ws.Rows(2).RowHeight = 40: ws.Rows(3).RowHeight = 30
    ws.Rows(1).Font.Bold = True: ws.Rows(2).Font.Italic = True
    ws.Range("A1").Interior.Color = vbRed: ws.Range("A2").Interior.Color = vbBlue: ws.Range("B2").NumberFormat = "0.00"
    ws.Range("A2:C4").FormatConditions.Delete
    ws.Range("A2:C4").FormatConditions.Add xlCellValue, xlGreater, "=5"
    ws.Range("B2:B4").Validation.Delete
    ws.Range("B2:B4").Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5
End Sub

Private Function Look(r As Range) As String
    Dim k As Long
    On Error Resume Next
    k = 0: k = r.Validation.Type
    Look = r.EntireRow.RowHeight & " " & r.EntireColumn.ColumnWidth & " " & r.Font.Bold & " " & r.Font.Italic & " " & r.Interior.Color & " " & r.NumberFormat & " " & r.FormatConditions.Count & " " & k
    Err.Clear
End Function

Public Function Inserted_Formats() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    For i = 0 To 1
        Looks ws: ws.Rows(2).Insert CopyOrigin:=i: P Look(ws.Range("A2")): Er: P Look(ws.Range("B2")): Er: P ws.Range("A3").FormatConditions(1).AppliesTo.Address: Er
        Looks ws: ws.Rows("2:3").Insert CopyOrigin:=i: P Look(ws.Range("A3")): Er: P Look(ws.Range("B3")): Er
        Looks ws: ws.Range("A2:B2").Insert xlShiftDown, i: P Look(ws.Range("A2")): Er: P Look(ws.Range("B2")): Er: P Look(ws.Range("C2")): Er
        Looks ws: ws.Range("B2").Insert xlShiftToRight, i: P Look(ws.Range("B2")): Er
    Next
    ws.Cells.Clear: ws.Columns(1).ColumnWidth = 20: ws.Columns(2).ColumnWidth = 5: ws.Columns(1).Font.Bold = True: ws.Range("B1:B3").Interior.Color = vbRed
    ws.Columns(2).Insert: P Look(ws.Range("B1")): Er
    ws.Columns(3).Insert CopyOrigin:=xlFormatFromRightOrBelow: P Look(ws.Range("C1")): Er
    ws.Columns(1).Insert CopyOrigin:=xlFormatFromRightOrBelow: P Look(ws.Range("A1")): Er
    ws.Columns(1).Insert: P Look(ws.Range("A1")): Er
    Inserted_Formats = Done()
End Function

Public Function Areas_Cleared() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A5:C5").Value = 5: P ws.Range("A5,C5").ClearContents: Er: P Held(ws.Range("A5:C5")): Er
    ws.Range("A5:C7").Value = 5: P ws.Range("A5,C7").ClearContents: Er: P Held(ws.Range("A5:C7")): Er
    ws.Range("A5:C7").Value = 5: P ws.Range("A5,C5").Clear: Er: P Held(ws.Range("A5:C7")): Er
    ws.Range("A5:C7").Value = 5: ws.Range("A5,C5").Value = Empty: P Held(ws.Range("A5:C7")): Er
    ws.Range("A5:C7").Value = 5: ws.Range("A5:A6,C5:C6").ClearContents: Note: P Held(ws.Range("A5:C7")): Er
    ws.Range("A1:C1").Merge: ws.Range("A5:C5").Value = 5: ws.Range("A5,C5").ClearContents: Note: P Held(ws.Range("A5:C5")): Er
    Areas_Cleared = Done()
End Function

Public Function Lines_Copied() As String
    Dim ws As Worksheet, other As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set other = ThisWorkbook.Worksheets("Sheet1")
    ws.Columns(1).ColumnWidth = 20: ws.Columns(2).ColumnWidth = 5: ws.Rows(2).RowHeight = 40: ws.Range("A1:B3").Value = 1
    ws.Columns("A:B").Copy ws.Columns("E:F"): P ws.Columns(5).ColumnWidth & " " & ws.Columns(6).ColumnWidth: Er
    ws.Columns("A:B").Copy ws.Range("H1"): P ws.Columns(8).ColumnWidth & " " & ws.Columns(9).ColumnWidth: Er
    ws.Range("A1:B3").Copy ws.Range("K1"): P ws.Columns(11).ColumnWidth & " " & ws.Columns(12).ColumnWidth: Er
    ws.Rows(2).Copy ws.Rows(6): P ws.Rows(6).RowHeight: Er
    ws.Rows(2).Copy ws.Range("A8:A9"): P ws.Rows(8).RowHeight & " " & ws.Rows(9).RowHeight: Er
    ws.Cells.Copy other.Cells: P other.Columns(1).ColumnWidth & " " & other.Columns(2).ColumnWidth & " " & other.Rows(2).RowHeight: Er
    other.Cells.Clear: other.Columns.ColumnWidth = 9: other.Rows.RowHeight = 14
    ws.Cells.Copy other.Range("A1"): P other.Columns(1).ColumnWidth & " " & other.Columns(2).ColumnWidth & " " & other.Rows(2).RowHeight & " " & other.Columns(3).ColumnWidth & " " & other.Rows(3).RowHeight: Er
    ws.Columns(2).Hidden = True: ws.Columns("A:B").Copy ws.Columns("N"): P ws.Columns("N").Hidden & " " & ws.Columns("O").Hidden & " " & ws.Columns("O").ColumnWidth: Er
    ws.Rows(2).Hidden = True: ws.Rows("2:3").Copy ws.Rows(12): P ws.Rows(12).Hidden & " " & ws.Rows(12).RowHeight: Er
    ws.Columns(1).Cut ws.Columns("Q"): P ws.Columns("Q").ColumnWidth & " " & ws.Columns(1).ColumnWidth: Er
    other.Cells.Clear: other.Columns.UseStandardWidth = True: other.Rows.UseStandardHeight = True
    Lines_Copied = Done()
End Function

Public Function Completed() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A9").Value = ws.Evaluate("{""Smith John"";""Miller Ann"";""smith jane"";12345;""Miller Ann"";""1a"";""x"";""Xy"";""z""}")
    For Each v In Array("Sm", "sm", "Smith J", "smith jo", "M", "m", "1", "12", "1a", "X", "xy", "z", "", "Miller Ann", "Miller Anne")
        P ws.Range("A10").AutoComplete(CStr(v)): Er
    Next
    P ws.Range("A12").AutoComplete("M"): Er: P ws.Range("B1").AutoComplete("M"): Er
    ws.Range("C1").Value = "above": ws.Range("C3").Value = "below": P ws.Range("C2").AutoComplete("a"): Er: P ws.Range("C2").AutoComplete("b"): Er
    ws.Range("D1").Value = "Head": ws.Range("D3").Value = "Hand": P ws.Range("D2").AutoComplete("H"): Er: P ws.Range("D2").AutoComplete("Ha"): Er
    ws.Range("E1").Formula = "=""Formula""": P ws.Range("E2").AutoComplete("F"): Er
    ws.Range("F2").Value = "current": P ws.Range("F2").AutoComplete("c"): Er
    ws.Range("G1").Value = "one": ws.Range("G3").Value = "over": P ws.Range("G4").AutoComplete("on"): Er
    Completed = Done()
End Function

Private Sub Ex(ws As Worksheet, given As Variant, ParamArray first() As Variant)
    Dim i As Long, n As Long
    On Error Resume Next
    ws.Cells.Clear: n = UBound(given) + 1
    For i = 1 To n: ws.Cells(i, 1).Value = given(i - 1): Next
    For i = 0 To UBound(first): ws.Cells(i + 1, 2).Value = first(i): Next
    Err.Clear
    ws.Range("B1").Resize(n).FlashFill: Note
    P Held(ws.Range("B1").Resize(n)): Er
End Sub

Public Function Flash_Fills() As String
    Dim ws As Worksheet, people As Variant
    On Error Resume Next
    Set ws = Fresh
    people = Array("John Smith", "Ann Miller", "Peter van Dyck", "Mary-Jane O'Neil", "Bob")
    Ex ws, people, "John": Ex ws, people, "Smith": Ex ws, people, "J. Smith": Ex ws, people, "Smith, John": Ex ws, people, "JS": Ex ws, people, "JOHN SMITH": Ex ws, people, "john.smith@example.org": Ex ws, people, "Hello John!"
    Ex ws, people, "John", "Ann": Ex ws, people, "smith", "miller"
    Ex ws, Array("Berlin (DE)", "Paris (FR)", "Rome (IT)", "Oslo"), "DE"
    Ex ws, Array("Berlin (DE)", "Paris (FR)", "Rome (IT)", "Oslo"), "Berlin"
    Ex ws, Array("AB-1234-x", "CD-5-y", "EF-678-zz"), "1234"
    Ex ws, Array("AB-1234-x", "CD-5-y", "EF-678-zz"), "x-AB"
    Ex ws, Array("2003-01-02", "2004-11-30", "1999-06-15"), "02.01.2003"
    Ex ws, Array("12.50 EUR", "7.25 USD", "100 GBP"), "EUR"
    Ex ws, Array("a1b2", "c3d4", "e5f6"), "zzz"
    Ex ws, Array("5551234567", "5559876543", "5550001111"), "(555) 123-4567"
    Ex ws, Array("name.one@example.org", "x.two@example.com"), "example"
    ws.Cells.Clear: ws.Range("A1:B4").Value = ws.Evaluate("{""John"",""Smith"";""Ann"",""Miller"";""Peter"",""Dyck"";""Bob"",""Lee""}"): ws.Range("C1").Value = "John Smith"
    ws.Range("C1").FlashFill: Note: P Held(ws.Range("C1:C4")): Er
    ws.Range("C2:C4").ClearContents: ws.Range("C1").Value = "Smith J.": ws.Range("C1:C4").FlashFill: Note: P Held(ws.Range("C1:C4")): Er
    ws.Range("C2:C4").ClearContents: ws.Range("C1:C2").AutoFill ws.Range("C1:C4"), xlFlashFill: Note: P Held(ws.Range("C1:C4")): Er
    ws.Range("C1:C4").ClearContents: ws.Range("C1:C4").FlashFill: Note: P Held(ws.Range("C1:C4")): Er
    ws.Range("A1").FlashFill: Note
    Flash_Fills = Done()
End Function

Public Function Justified() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    Const text = "The quick brown fox jumps over the lazy dog and runs away into the wide forest where nobody ever found it again"
    For i = 1 To 3
        ws.Cells.Clear: ws.Columns("A:C").ColumnWidth = 12
        ws.Range("A1").Value = text
        P ws.Range("A1").Resize(12, i).Justify: Er: P Held(ws.Range("A1:A12")): Er
    Next
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Range("A1:C2").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = "one two": ws.Range("A2").Value = "three four five six seven": ws.Range("A3").Value = "eight": ws.Range("A5").Value = "nine ten eleven twelve thirteen": P ws.Range("A1:B9").Justify: Er: P Held(ws.Range("A1:A10")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 5: ws.Range("A2").Value = "x": P ws.Range("A1:A4").Justify: Er: P Held(ws.Range("A1:A4")): Er
    ws.Cells.Clear: ws.Range("A1").Value = "averyveryverylongwordthatdoesnotfit and more": P ws.Range("A1:A6").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: ws.Range("B1:B3").Value = "b": P ws.Range("A1:B6").Justify: Er: P Held(ws.Range("A1:B6")): Er
    ws.Cells.Clear: P ws.Range("A1:B6").Justify: Er
    ws.Cells.Clear: ws.Range("A1").Value = "two  blanks   and" & vbLf & "a break": P ws.Range("A1:A6").Justify: Er: P Held(ws.Range("A1:A6")): Er
    Justified = Done()
End Function

Public Function Filled_On() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:B1").Value = Array(1, 2): ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1:B1").Value = Array(1, "x"): ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1:B1").Value = Array(5, "Item 1"): ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1:C1").Value = Array(5, "x", 1.5): ws.Range("A1:C1").AutoFill ws.Range("A1:C3"): Note: P Held(ws.Range("A1:C3")): Er
    ws.Cells.Clear: ws.Range("A1:B1").Value = Array(5, #1/2/2003#): ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 5: ws.Range("B1").Formula = "=A1*2": ws.Range("A1:B1").AutoFill ws.Range("A1:B3"): Note: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 5: ws.Range("A2").Value = "x": ws.Range("A1:A2").AutoFill ws.Range("A1:C2"): Note: P Held(ws.Range("A1:C2")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 5: ws.Range("A2").Value = 7: ws.Range("A1:A2").AutoFill ws.Range("A1:C2"): Note: P Held(ws.Range("A1:C2")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: P ws.Range("A1").AutoFill(ws.Range("A1:B3")): Er: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: P ws.Range("A1:A2").AutoFill(ws.Range("A1:C5")): Er: P Held(ws.Range("A1:C5")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("B1").Value = 5: P ws.Range("A1:B1").AutoFill(ws.Range("A1:D3")): Er: P Held(ws.Range("A1:D3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("B1").Value = "x": ws.Range("A1:B1").AutoFill ws.Range("A1:B3"), xlFillCopy: Note: P Held(ws.Range("A1:B3")): Er
    Filled_On = Done()
End Function

Public Function Unfinished() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each v In Array("=SUM(1,2", "=(1+2", "=LEN(""x", "=Missing(", "=1+", "=SUM(", "=ROUND(1.25,1", "=IF(TRUE,1,2", "={1,2", "=1+(2*(3+4)", "=SUM(1,2))", "=SUM", "=1 2", "=A1:", "=""x")
        ws.Range("A1:H1").Clear: Err.Clear
        ws.Range("A1").Formula = v: Note: P Held(ws.Range("A1")): Er
        ws.Range("B1").Value = v: Note: P Held(ws.Range("B1")): Er
        ws.Range("C1").Formula2 = v: Note: P Held(ws.Range("C1")): Er
        ws.Range("D1").FormulaArray = v: Note: P Held(ws.Range("D1")): Er
        ws.Range("E1:F1").FormulaArray = v: Note: P Held(ws.Range("E1:F1")): Er
        ws.Range("G1:H1").Formula = v: Note: P Held(ws.Range("G1:H1")): Er
    Next
    Unfinished = Done()
End Function
