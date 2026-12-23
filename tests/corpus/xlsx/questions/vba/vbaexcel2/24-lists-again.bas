' Sorting and filtering once more: what Range.Sort leaves in the Sort objects, tables and filters sorted in all ways, keys and orders given wrongly, criteria read
' back; and outlines Excel makes of formulas by itself.
'== Questions
Option Explicit

Private Sub People(ws As Worksheet, Optional address As String = "A1")
    With ws.Range(address)
        .Resize(1, 4).Value = Array("Name", "Town", "Age", "Paid")
        .Offset(1, 0).Resize(1, 4).Value = Array("Dora", "Ulm", 31, 12.5)
        .Offset(2, 0).Resize(1, 4).Value = Array("adam", "Kiel", 45, 7)
        .Offset(3, 0).Resize(1, 4).Value = Array("Carl", "Ulm", 28, 12.5)
        .Offset(4, 0).Resize(1, 4).Value = Array("Bea", "Bonn", 45, 99)
        .Offset(5, 0).Resize(1, 4).Value = Array("Adam", "Ulm", 9, 0)
    End With
End Sub

Private Function Names(r As Range) As String
    Dim c As Range
    For Each c In r.Columns(1).Cells
        Names = Names & IIf(Len(Names) > 0, " ", "") & IIf(IsError(c.Value), "err", CStr(c.Text))
    Next
End Function

' What a Sort object holds: its range, headers, case, direction, and its keys.
Private Function Told(s As Sort) As String
    Dim f As SortField, t As String, a As String
    On Error Resume Next
    a = "-"
    a = s.Rng.Address(False, False)
    t = a & " " & s.Header & " " & s.MatchCase & " " & s.Orientation & " " & s.SortMethod & " " & s.SortFields.Count
    For Each f In s.SortFields
        a = "-"
        a = f.Key.Address(False, False)
        t = t & " [" & a & " " & f.SortOn & " " & f.Order & " " & f.DataOption & " " & f.Priority & "]"
    Next
    Told = t
End Function

Public Function What_Sort_Leaves() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlYes: Note: P Told(ws.Sort): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("C3"), Order1:=xlAscending, Key2:=ws.Range("A1"), Order2:=xlDescending, Header:=xlNo, MatchCase:=True: Note: P Told(ws.Sort): Er
    P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Clear: People ws: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"), Header:=xlGuess: Note: P Told(ws.Sort): Er
    ws.Range("A1").Sort Key1:=ws.Range("B1"), Header:=xlYes: Note: P Told(ws.Sort): Er
    ws.Range("A1").Sort Key1:="Paid", Header:=xlYes, DataOption1:=xlSortTextAsNumbers: Note: P Told(ws.Sort): Er
    ws.Range("A1").Sort Key1:="Paid", Header:=xlNo: Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Clear: People ws: ws.Range("F1:I1").Value = Array(3, 1, 4, 2): ws.Range("F1:I1").Sort Key1:=ws.Range("F1"), Header:=xlNo, Orientation:=xlLeftToRight: Note: P Told(ws.Sort): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes, Orientation:=xlTopToBottom, MatchCase:=False: Note
    ws.Sort.SortFields.Clear: Note: P Told(ws.Sort): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("B1"): Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.Header = xlNo: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Clear: People ws: ws.Sort.SortFields.Clear: ws.Sort.SortFields.Add ws.Range("A1:A6"), , xlDescending: ws.Sort.SetRange ws.Range("A1:D6"): ws.Sort.Header = xlYes: ws.Sort.Apply: Note: P Told(ws.Sort): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes: ws.Rows(1).Insert: Note: P Told(ws.Sort): Er
    ws.Range("A3:D4").ClearContents: P Told(ws.Sort): Er
    What_Sort_Leaves = Done()
End Function

Public Function Sorted_Tables() As String
    Dim ws As Worksheet, lo As ListObject
    On Error Resume Next
    Set ws = Fresh
    People ws: Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), , xlYes)
    lo.DataBodyRange.Sort Key1:=ws.Range("C2"), Order1:=xlAscending, Header:=xlNo: Note: P Held(lo.Range): Er
    P Told(lo.Sort): Er: P Told(ws.Sort): Er
    lo.DataBodyRange.Sort Key1:=ws.Range("A2"), Order1:=xlAscending, Header:=xlYes: Note: P Names(lo.Range): Er
    lo.Range.Sort Key1:=ws.Range("C1"), Order1:=xlDescending, Header:=xlNo: Note: P Names(lo.Range): Er
    P Told(lo.Sort): Er: P Told(ws.Sort): Er
    Set ws = Fresh
    People ws: Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), , xlYes)
    lo.Range.Sort Key1:=ws.Range("C1"), Order1:=xlDescending, Header:=xlYes: Note: P Names(lo.Range): Er
    P Told(lo.Sort): Er: P Told(ws.Sort): Er
    ws.Range("A3").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes: Note: P Names(lo.Range): Er
    ws.Range("A3").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlGuess: Note: P Names(lo.Range): Er
    ws.Range("A2:B4").Sort Key1:=ws.Range("A2"), Order1:=xlAscending, Header:=xlNo: Note: P Held(lo.Range): Er
    P Told(lo.Sort): Er
    lo.ListColumns(3).DataBodyRange.Sort Key1:=ws.Range("C2"), Order1:=xlAscending, Header:=xlNo: Note: P Held(lo.Range): Er
    lo.Sort.SortFields.Clear: lo.Sort.SortFields.Add ws.Range("A1"): lo.Sort.Header = xlNo: Note: P lo.Sort.Header: Er
    lo.Sort.SetRange ws.Range("A1:B4"): Note: lo.Sort.Apply: Note: P Held(lo.Range): Er
    P Told(lo.AutoFilter.Sort): Er
    lo.ShowTotals = True: lo.Sort.SortFields.Clear: lo.Sort.SortFields.Add lo.ListColumns(1).Range, , xlDescending: lo.Sort.Apply: Note: P Names(lo.Range): Er
    P Told(lo.Sort): Er
    lo.Range.Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes: Note: P Names(lo.Range): Er
    Sorted_Tables = Done()
End Function

Public Function Sorted_Filters() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws: ws.Range("A1:D6").AutoFilter
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlYes: Note: P Told(ws.AutoFilter.Sort): Er
    P Told(ws.Sort): Er
    ws.AutoFilter.Sort.SortFields.Add ws.Range("C1"): ws.AutoFilter.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    P Told(ws.AutoFilter.Sort): Er: P Told(ws.Sort): Er
    ws.AutoFilter.Sort.SetRange ws.Range("A1:D4"): Note: P Told(ws.AutoFilter.Sort): Er
    ws.AutoFilter.Sort.Header = xlNo: Note: P ws.AutoFilter.Sort.Header: Er
    ws.AutoFilter.Sort.Orientation = xlLeftToRight: Note: P ws.AutoFilter.Sort.Orientation: Er
    ws.AutoFilter.Sort.MatchCase = True: Note: P ws.AutoFilter.Sort.MatchCase: Er
    ws.AutoFilter.Sort.SortFields.Clear: ws.AutoFilter.Sort.SortFields.Add2 Key:=ws.Range("A1:A6"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal: ws.AutoFilter.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").AutoFilter 2, "Ulm": ws.AutoFilter.Sort.SortFields.Clear: ws.AutoFilter.Sort.SortFields.Add ws.Range("C1"): ws.AutoFilter.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.AutoFilter.ShowAllData: P Names(ws.Range("A1:A6")): Er: P Told(ws.AutoFilter.Sort): Er
    ws.AutoFilterMode = False: ws.Range("A1:D6").AutoFilter: P Told(ws.AutoFilter.Sort): Er
    Sorted_Filters = Done()
End Function

Public Function Fields() As String
    Dim ws As Worksheet, f As SortField
    On Error Resume Next
    Set ws = Fresh
    People ws: ws.Sort.SetRange ws.Range("A1:D6"): ws.Sort.Header = xlYes
    ws.Sort.SortFields.Add ws.Range("A1"), 9: Note: P Told(ws.Sort): Er
    ws.Sort.SortFields.Add ws.Range("A1"), xlSortOnValues, 5: Note: P Told(ws.Sort): Er
    ws.Sort.SortFields.Add ws.Range("A1"), xlSortOnValues, xlAscending, , 7: Note: P Told(ws.Sort): Er
    ws.Sort.SortFields.Add ws.Range("A1:B6"): Note: P Told(ws.Sort): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields.Clear: ws.Sort.SortFields.Add ws.Range("A1,C1"): Note: P Told(ws.Sort): Er
    ws.Sort.SortFields.Clear: ws.Sort.SortFields.Add ThisWorkbook.Worksheets("Sheet1").Range("A1"): Note: P Told(ws.Sort): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields.Clear: ws.Sort.SortFields.Add ws.Range("C1"): ws.Sort.SortFields.Add ws.Range("C1"), , xlDescending: Note: P Told(ws.Sort): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields.Clear: Set f = ws.Sort.SortFields.Add(ws.Range("A1"))
    f.Order = 7: Note: P f.Order: Er
    f.SortOn = xlSortOnCellColor: Note: P f.SortOn: Er: P TypeName(f.SortOnValue): Er
    P f.SortOnValue.Color: Er: P f.SortOnValue.ColorIndex: Er
    f.SortOn = 8: Note: P f.SortOn: Er
    f.SortOn = xlSortOnFontColor: Note: P TypeName(f.SortOnValue): Er: P f.SortOnValue.Color: Er
    f.SortOn = xlSortOnIcon: Note: P TypeName(f.SortOnValue): Er
    f.SortOn = xlSortOnValues: f.DataOption = 9: Note: P f.DataOption: Er
    f.Priority = 5: Note: P f.Priority: Er
    f.Priority = 0: Note: P f.Priority: Er
    f.CustomOrder = "Ulm,Kiel,Bonn": Note: P f.CustomOrder: Er
    f.CustomOrder = 3: Note: P f.CustomOrder: Er
    f.CustomOrder = 99: Note: P f.CustomOrder: Er
    f.CustomOrder = "": Note: P f.CustomOrder: Er
    f.SubField = "x": Note: P f.SubField: Er
    f.ModifyKey ws.Range("A1:B2"): Note: P f.Key.Address: Er
    f.Delete: Note: P f.Order: Er: P f.Key.Address: Er
    P ws.Sort.SortFields.Add(ws.Range("B2:B6"), , , "Ulm,Bonn,Kiel").CustomOrder: Er
    ws.Sort.Apply: Note: P Names(ws.Range("B1:B6")): Er
    ws.Sort.SortFields.Clear: P ws.Sort.SortFields.Add(ws.Range("B2:B6"), , , Array("Bonn", "Ulm", "Kiel")).CustomOrder: Er
    ws.Sort.SortFields.Clear: P ws.Sort.SortFields.Add(ws.Range("B2:B6"), , , 4).CustomOrder: Er
    ws.Sort.Header = 7: Note: P ws.Sort.Header: Er
    ws.Sort.Orientation = 5: Note: P ws.Sort.Orientation: Er
    ws.Sort.SortMethod = xlStroke: Note: P ws.Sort.SortMethod: Er
    ws.Sort.SortMethod = 5: Note: P ws.Sort.SortMethod: Er
    ws.Sort.SetRange ws.Range("A1:B2,D1:D2"): Note: P Told(ws.Sort): Er
    ws.Sort.SetRange ws.Range("B2"): Note: P Told(ws.Sort): Er
    ws.Sort.SortFields.Clear: ws.Sort.SortFields.Add ws.Range("A1"), , xlDescending: ws.Sort.Header = xlYes: ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er: P Told(ws.Sort): Er
    ws.Sort.SetRange ThisWorkbook.Worksheets("Sheet1").Range("A1:B3"): Note: P Told(ws.Sort): Er
    P ws.Sort.SortFields(0): Er: P ws.Sort.SortFields("A"): Er: P ws.Sort.SortFields.Item(2): Er
    ws.Sort.SortFields.Clear: ws.Sort.SetRange ws.Range("A1:D6"): ws.Sort.SortFields.Add(ws.Range("A1:A6"), xlSortOnIcon).SetIcon ThisWorkbook.IconSets(1)(2): Note: P Told(ws.Sort): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    Fields = Done()
End Function

Public Function Lists() As String
    Dim ws As Worksheet, i As Long, v As Variant
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 9
        v = Application.GetCustomListContents(i): P v: Er
    Next
    For i = 0 To 10
        ws.Range("A1:A8").Value = Application.Transpose(Array("Sonntag", "Feb", "Mo", "Dienstag", "Januar", "x", "So", "Di"))
        ws.Range("A1:A8").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlNo, OrderCustom:=i: Note: P Names(ws.Range("A1:A8")): Er
    Next
    ws.Range("A1:A8").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlNo, OrderCustom:=2: Note: P Names(ws.Range("A1:A8")): Er: P ws.Sort.SortFields(1).CustomOrder: Er
    Lists = Done()
End Function

Private Sub C(ws As Worksheet, field As Variant, one As Variant, Optional op As Long = 1, Optional two As Variant)
    Dim i As Long, t As String, v As Variant
    On Error Resume Next
    If IsMissing(two) Then ws.Range("A1:D6").AutoFilter field, one, op Else ws.Range("A1:D6").AutoFilter field, one, op, two
    Note
    With ws.AutoFilter.Filters(field)
        t = .On
        v = "-": v = .Criteria1: t = t & " " & IIf(IsObject(.Criteria1), "obj", Show(v))
        v = "-": v = .Operator: t = t & " " & Show(v)
        v = "-": v = .Criteria2: t = t & " " & Show(v)
        v = "-": v = .Count: t = t & " " & Show(v)
    End With
    Err.Clear
    t = t & " :"
    For i = 2 To 6
        If Not ws.Rows(i).Hidden Then t = t & " " & ws.Cells(i, 1).Value
    Next
    P t: Er
    ws.ShowAllData
    Err.Clear
End Sub

Public Function Read_Back() As String
    Dim ws As Worksheet, x As Variant
    On Error Resume Next
    Set ws = Fresh
    People ws: ws.Range("A1:D6").AutoFilter
    C ws, 4, 12.5: C ws, 4, "12.5": C ws, 4, "12,5": C ws, 4, ">7.5": C ws, 4, ">7,5": C ws, 4, "=12,5": C ws, 4, "=12.5"
    C ws, 3, 45: C ws, 3, 45#: C ws, 3, "45": C ws, 3, "<>45": C ws, 3, "< 45": C ws, 3, "=>45": C ws, 3, "=< 45": C ws, 3, True: C ws, 3, DateSerial(1900, 1, 31)
    C ws, 2, "Ulm": C ws, 2, "u*": C ws, 2, "=*l*": C ws, 2, "<>Ulm": C ws, 2, ">K": C ws, 2, "=": C ws, 2, "<>": C ws, 2, "": C ws, 2, Empty: C ws, 2, "=Ulm ": C ws, 2, "ULM"
    C ws, 2, Array("Ulm"), xlFilterValues: C ws, 2, Array("Ulm", "Bonn"), xlFilterValues: C ws, 2, Array("Ulm", "Bonn", "Kiel"), xlFilterValues: C ws, 2, "Ulm", xlFilterValues
    C ws, 2, Array("Ulm", "Bonn", "Rom", "="), xlFilterValues: C ws, 2, Array("Ulm", "Bonn"): C ws, 4, Array("12,5", "7", "0"), xlFilterValues: C ws, 4, Array("12.5", "7", "0"), xlFilterValues: C ws, 4, Array(12.5, 7, 0), xlFilterValues
    C ws, 2, "Ulm", xlOr, "Kiel": C ws, 2, "Ulm", xlAnd, "Kiel": C ws, 2, "Ulm", xlOr: C ws, 3, ">9", xlAnd, "<45": C ws, 3, ">9", 99, "<45": ws.Range("A1:D6").AutoFilter Field:=3, Operator:=xlOr, Criteria2:="45": Note: P ws.AutoFilter.Filters(3).On: Er: C ws, 3, "<>45", xlAnd, "<>9"
    C ws, 3, 2, xlTop10Items: C ws, 3, "2", xlBottom10Items: C ws, 3, 40, xlTop10Percent: C ws, 3, 40, xlBottom10Percent: C ws, 3, 0, xlTop10Items: C ws, 3, 501, xlTop10Items: C ws, 3, "x", xlTop10Items: C ws, 2, 2, xlTop10Items
    C ws, 3, xlFilterAboveAverage, xlFilterDynamic: C ws, 3, xlFilterToday, xlFilterDynamic: C ws, 3, 99, xlFilterDynamic
    C ws, 1, vbRed, xlFilterCellColor: C ws, 1, 0, xlFilterNoFill: C ws, 1, 0, xlFilterAutomaticFontColor: C ws, 1, vbRed, xlFilterFontColor
    P ws.AutoFilter.Filters(0).On: Er: P ws.AutoFilter.Filters(5).On: Er: P ws.AutoFilter.Filters("x").On: Er: P ws.AutoFilter.Filters("2").On: Er
    ws.Range("A1:D6").AutoFilter Field:=2, VisibleDropDown:=False: Note: P ws.AutoFilter.Filters(2).On: Er: P ws.FilterMode: Er
    ws.Range("A1:D6").AutoFilter Field:=2, Criteria1:="Ulm", VisibleDropDown:=False: Note: P ws.AutoFilter.Filters(2).On: Er: P ws.FilterMode: Er
    ws.AutoFilter.Filters(2).Operator = xlOr: Note: P ws.AutoFilter.Filters(2).Operator: Er
    ws.Range("A1:D6").AutoFilter Field:=2: Note: P ws.AutoFilter.Filters(2).On: Er
    x = ws.Range("A1:D6").AutoFilter(2, "Ulm"): P x: Er: x = ws.Range("A1:D6").AutoFilter: P x: Er: P ws.AutoFilterMode: Er: P ws.Rows(3).Hidden: Er
    ws.Range("A1:D6").AutoFilter 1: Note: P ws.AutoFilterMode: Er
    ws.AutoFilterMode = False: ws.Range("B1:C6").AutoFilter 2, ">30": Note: P ws.AutoFilter.Range.Address: Er: P ws.AutoFilter.Filters.Count: Er
    ws.Range("A1").AutoFilter 1, "Bea": Note: P ws.AutoFilter.Range.Address: Er: P ws.AutoFilter.Filters(1).Criteria1: Er
    Read_Back = Done()
End Function

' The levels Excel gives rows and columns by itself, and where it takes the totals to stand.
Private Sub A(ws As Worksheet, Optional area As String = "A1:J12")
    Dim i As Long, t As String
    On Error Resume Next
    ws.Range(area).AutoOutline
    Note
    For i = 1 To 12: t = t & ws.Rows(i).OutlineLevel: Next
    t = t & " "
    For i = 1 To 10: t = t & ws.Columns(i).OutlineLevel: Next
    P t & " " & ws.Outline.SummaryRow & " " & ws.Outline.SummaryColumn: Er
    ws.Cells.ClearOutline
    ws.Outline.SummaryRow = xlSummaryBelow
    ws.Outline.SummaryColumn = xlSummaryOnRight
    ws.Cells.Clear
    ws.Range("A1:C5").Value = 2
    Err.Clear
End Sub

Public Function Outlines_By_Itself() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C5").Value = 2
    A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=A1+A2+A3+A4+A5": A ws
    ws.Range("A6").Formula = "=A5": A ws
    ws.Range("A6").Formula = "=A5+A4": A ws
    ws.Range("A6").Formula = "=A1+A3+A5": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)*2+1": A ws
    ws.Range("A6").Formula = "=SUM(A2:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A4)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)": A ws
    ws.Range("A8").Formula = "=SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM($A$1:$A$5)": A ws
    ws.Range("A6").Formula = "=SUBTOTAL(9,A1:A5)": A ws
    ws.Range("A6").Formula = "=MAX(A1:A5)-MIN(A1:A5)": A ws
    ws.Range("A6").Formula = "=COUNT(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:B5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5,C1:C5)": A ws
    ws.Range("A6").Formula = "=SUM(B1:B5)": A ws
    ws.Range("A6").Formula = "=SUM(Sheet1!A1:A5)": A ws
    ws.Range("A6:A7").Formula = "=SUM(A$1:A$5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("B6").Formula = "=SUM(B3:B5)": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A6").Formula = "=SUM(A4:A5)": ws.Range("A7").Formula = "=A3+A6": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A6").Formula = "=SUM(A4:A5)": ws.Range("A7").Formula = "=SUM(A1:A6)": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A6").Formula = "=SUM(A4:A5)": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A8").Formula = "=SUM(A6:A7)": A ws
    ws.Range("A1").Formula = "=SUM(A2:A5)": A ws
    ws.Range("A1").Formula = "=SUM(A2:A3)": ws.Range("A6").Formula = "=SUM(A4:A5)": A ws
    ws.Range("A1").Formula = "=SUM(A2:A3)": ws.Range("A4").Formula = "=SUM(A5:A6)": ws.Range("A9").Formula = "=SUM(A7:A8)": A ws
    ws.Range("D1").Formula = "=SUM(A1:C1)": A ws
    ws.Range("D2").Formula = "=A2+B2+C2": A ws
    ws.Range("A1").Formula = "=SUM(B1:C1)": A ws
    ws.Range("D1:D5").Formula = "=SUM(A1:C1)": ws.Range("A6:D6").Formula = "=SUM(A1:A5)": A ws, "A1:D3"
    ws.Range("D1:D5").Formula = "=SUM(A1:C1)": ws.Range("A6:D6").Formula = "=SUM(A1:A5)": A ws, "B2"
    ws.Range("C1:C5").Formula = "=A1*B1": A ws
    ws.Range("C1:C5").Formula = "=B1*2": A ws
    ws.Range("C1").Formula = "=SUM(A1:B1)": ws.Range("F1").Formula = "=SUM(D1:E1)": ws.Range("G1").Formula = "=C1+F1": A ws
    ws.Range("A2").Formula = "=A1+1": ws.Range("A3").Formula = "=A2+1": ws.Range("A4").Formula = "=A3+1": A ws
    ws.Range("C6").Formula = "=SUM(C1:C5)": ws.Range("C12").Formula = "=SUM(C7:C11)": ws.Range("C8:C11").Value = 1: A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A5").Formula = "=SUM(A3:A4)": ws.Range("A7").Formula = "=SUM(A5:A6)": A ws
    Outlines_By_Itself = Done()
End Function
