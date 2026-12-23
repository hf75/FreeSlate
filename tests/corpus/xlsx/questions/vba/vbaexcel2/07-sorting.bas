' Sorting: Range.Sort with all its arguments and what stays of them, the Sort objects of sheets, filters and tables, their fields.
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

' The first column of a range in one line.
Private Function Names(r As Range) As String
    Dim c As Range
    For Each c In r.Columns(1).Cells
        Names = Names & IIf(Len(Names) > 0, " ", "") & IIf(IsError(c.Value), "err", CStr(c.Text))
    Next
End Function

Public Function ByOneKey() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws
    P ws.Range("A1:D6").Sort(ws.Range("A1"), xlAscending, , , , , , xlYes): Er: P Names(ws.Range("A1:A6")): Er: P Held(ws.Range("A1:D6")): Er
    P ws.Range("A1:D6").Sort(Key1:=ws.Range("C1"), Order1:=xlDescending, Header:=xlYes): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A1").Sort(Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A1").CurrentRegion.Sort(Key1:="Age", Order1:=xlAscending, Header:=xlYes): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A1").CurrentRegion.Sort(Key1:="D1", Order1:=xlAscending, Header:=xlYes): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("B2"), Order1:=xlAscending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("B4"), Order1:=xlDescending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Columns(1), Order1:=xlAscending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("F2"), Order1:=xlAscending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("A9"), Order1:=xlDescending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=5, Order1:=xlDescending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("C2:D2"), Order1:=xlAscending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6,F1:F2").Sort(Key1:=ws.Range("A2"), Order1:=xlAscending, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("A2:D6").Sort(Key1:=ws.Range("A2"), Order1:=5, Header:=xlNo): Er: P Names(ws.Range("A1:A6")): Er
    P ws.Range("H1").Sort(Key1:=ws.Range("H1"), Order1:=xlAscending, Header:=xlNo): Er
    P ws.Range("H1:H3").Sort(Key1:=ws.Range("H1"), Order1:=xlAscending, Header:=xlNo): Er
    P ws.Range("A2:D6").Sort(Key1:=ThisWorkbook.Worksheets("Sheet1").Range("A2"), Order1:=xlAscending, Header:=xlNo): Er
    P ws.Range("C2:C6").Sort(ws.Range("C2")): Er: P Held(ws.Range("A2:C6")): Er
    ByOneKey = Done()
End Function

Public Function ByMoreKeys() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("B1"), Order1:=xlAscending, Key2:=ws.Range("A1"), Order2:=xlAscending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("B1"), Order1:=xlDescending, Key2:=ws.Range("A1"), Order2:=xlDescending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("D1"), Order1:=xlAscending, Key2:=ws.Range("C1"), Order2:=xlAscending, Key3:=ws.Range("A1"), Order3:=xlAscending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("C1"), Order1:=xlAscending, Key3:=ws.Range("A1"), Order3:=xlDescending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key2:=ws.Range("A1"), Order2:=xlAscending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Key2:=ws.Range("A1"), Order2:=xlDescending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    P ws.Sort.SortFields.Count: Er
    ByMoreKeys = Done()
End Function

Public Function Headers() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlGuess: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlNo: P Names(ws.Range("A1:A6")): Er
    ws.Cells.Clear: People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("C1"), Order1:=xlAscending: P Names(ws.Range("A1:A6")): Er
    ws.Cells.Clear: People ws
    ws.Range("A1:D6").Sort ws.Range("C1"): P Names(ws.Range("A1:A6")): Er
    ws.Cells.Clear
    ws.Range("A1:A5").Value = Application.Transpose(Array("x", "c", "a", "b", "d"))
    ws.Range("A1:A5").Sort ws.Range("A1"), xlAscending, Header:=xlGuess: P Names(ws.Range("A1:A5")): Er
    ws.Range("A1:A5").Value = Application.Transpose(Array("x", 3, 1, 2, 5))
    ws.Range("A1:A5").Sort ws.Range("A1"), xlAscending, Header:=xlGuess: P Names(ws.Range("A1:A5")): Er
    ws.Range("A1:A5").Value = Application.Transpose(Array("x", "c", "a", "b", "d")): ws.Range("A1").Font.Bold = True
    ws.Range("A1:A5").Sort ws.Range("A1"), xlAscending, Header:=xlGuess: P Names(ws.Range("A1:A5")): Er
    ws.Range("A1").Font.Bold = False: ws.Range("A1:B5").Value = [{"n",1;"c",2;"a",3;"b",4;"d",5}]
    ws.Range("A1:B5").Sort ws.Range("A1"), xlAscending, Header:=xlGuess: P Held(ws.Range("A1:B5")): Er
    ws.Range("A1:B5").Value = [{"n","m";"c",2;"a",3;"b",4;"d",5}]
    ws.Range("A1:B5").Sort ws.Range("A1"), xlAscending, Header:=xlGuess: P Held(ws.Range("A1:B5")): Er
    Headers = Done()
End Function

' What the arguments left out are: what the call before used on the same sheet.
Public Function Kept() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes, MatchCase:=True: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlYes: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes, MatchCase:=False: P Names(ws.Range("A1:A6")): Er
    ws.Range("F1:I1").Value = Array(3, 1, 4, 2)
    ws.Range("F1:I1").Sort Key1:=ws.Range("F1"), Order1:=xlAscending, Header:=xlNo, Orientation:=xlLeftToRight: P Held(ws.Range("F1:I1")): Er
    ws.Range("F1:I1").Value = Array(3, 1, 4, 2)
    ws.Range("F1:I1").Sort Key1:=ws.Range("F1"), Order1:=xlAscending, Header:=xlNo: P Held(ws.Range("F1:I1")): Er
    ws.Range("A2:D6").Sort Key1:=ws.Range("A2"), Order1:=xlAscending, Header:=xlNo: P Held(ws.Range("A2:D6")): Er
    ws.Range("A2:D6").Sort Key1:=ws.Range("A2"), Order1:=xlAscending, Header:=xlNo, Orientation:=xlTopToBottom: P Held(ws.Range("A2:D6")): Er
    ws.Range("K1:K5").Value = Application.Transpose(Array("Wed", "Mon", "Sun", "Fri", "Tue"))
    ws.Range("K1:K5").Sort Key1:=ws.Range("K1"), Order1:=xlAscending, Header:=xlNo, OrderCustom:=1: P Names(ws.Range("K1:K5")): Er
    P Application.CustomListCount: Er
    Kept = Done()
End Function

Public Function Kinds() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "b": ws.Range("A2").Value = 5: ws.Range("A3").Value = True: ws.Range("A5").Value = "'7": ws.Range("A5").Value = "'7"
    ws.Range("A6").Value = CVErr(xlErrNA): ws.Range("A7").Value = -3: ws.Range("A8").Value = "B": ws.Range("A9").Value = False: ws.Range("A10").Value = "": ws.Range("A11").Formula = "=""""": ws.Range("A12").Value = "a-b": ws.Range("A13").Value = "ab": ws.Range("A14").Value = DateSerial(2020, 1, 1)
    ws.Range("B1:B14").Formula = "=ROW()": ws.Range("B1:B14").Value = ws.Range("B1:B14").Value
    ws.Range("A1:B14").Sort ws.Range("A1"), xlAscending, Header:=xlNo: P Held(ws.Range("A1:B14")): Er
    ws.Range("A1:B14").Sort ws.Range("A1"), xlDescending, Header:=xlNo: P Held(ws.Range("A1:B14")): Er
    ws.Range("A1:B14").Sort ws.Range("A1"), xlAscending, Header:=xlNo, DataOption1:=xlSortTextAsNumbers: P Held(ws.Range("A1:B14")): Er
    ws.Range("A1:B14").Sort ws.Range("A1"), xlAscending, Header:=xlNo, MatchCase:=True: P Held(ws.Range("A1:B14")): Er
    ws.Range("A1:B14").Sort ws.Range("B1"), xlAscending, Header:=xlNo, MatchCase:=False: P Held(ws.Range("A1:B14")): Er
    Kinds = Done()
End Function

Public Function Formulas() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A4").Value = Application.Transpose(Array(3, 1, 4, 2))
    ws.Range("B1:B4").Formula = "=A1*10": ws.Range("C1:C4").Formula = "=$A$1": ws.Range("D2").Formula = "=A1": ws.Range("F1").Formula = "=A1"
    ws.Range("A1:D4").Sort ws.Range("A1"), xlAscending, Header:=xlNo: P Held(ws.Range("A1:F4")): Er
    ws.Range("A2").Interior.Color = vbYellow: ws.Range("A2").AddComment "note": ws.Rows(2).RowHeight = 30
    ws.Range("A1:D4").Sort ws.Range("A1"), xlDescending, Header:=xlNo: P Held(ws.Range("A1:F4")): Er
    P ws.Range("A3").Interior.Color: Er: P ws.Range("A2").Interior.Color: Er: P ws.Range("A3").Comment.Text: Er: P ws.Range("A2").Comment.Text: Er: P ws.Rows(3).RowHeight: Er
    ws.Range("A1:B1").Merge
    ws.Range("A1:D4").Sort ws.Range("A1"), xlAscending, Header:=xlNo: Note
    ws.Range("A1:B1").UnMerge: ws.Rows(2).Hidden = True
    ws.Range("A1:D4").Sort ws.Range("A1"), xlAscending, Header:=xlNo: Note: P Held(ws.Range("A1:F4")): Er
    ws.Protect
    ws.Range("A1:D4").Sort ws.Range("A1"), xlAscending, Header:=xlNo: Note
    Formulas = Done()
End Function

Public Function SheetsSort() As String
    Dim ws As Worksheet, f As Object
    On Error Resume Next
    Set ws = Fresh
    People ws
    P TypeName(ws.Sort): Er: P ws.Sort.SortFields.Count: Er: P ws.Sort.Header: Er: P ws.Sort.MatchCase: Er: P ws.Sort.Orientation: Er: P ws.Sort.SortMethod: Er: P ws.Sort.Rng: Er
    ws.Sort.Apply: Note
    P ws.Sort.SortFields.Add(ws.Range("C2:C6"), xlSortOnValues, xlDescending): Er
    P ws.Sort.SortFields.Count: Er
    ws.Sort.Apply: Note
    ws.Sort.SetRange ws.Range("A1:D6"): Note
    P ws.Sort.Rng.Address: Er
    ws.Sort.Header = xlYes: Note: P ws.Sort.Header: Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    Set f = ws.Sort.SortFields(1)
    P TypeName(f): Er: P f.Key.Address: Er: P f.SortOn: Er: P f.Order: Er: P f.DataOption: Er: P f.Priority: Er: P f.SubField: Er: P f.SortOnValue: Er
    f.Order = xlAscending: Note: ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    P ws.Sort.SortFields.Add2(Key:=ws.Range("A1"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal).Key.Address: Er
    P ws.Sort.SortFields.Count: Er: ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    P ws.Sort.SortFields(2).Priority: Er: ws.Sort.SortFields(2).Priority = 1: Note: P ws.Sort.SortFields(1).Key.Address: Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields(1).ModifyKey ws.Range("B1"): Note: P ws.Sort.SortFields(1).Key.Address: Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields(1).Delete: Note: P ws.Sort.SortFields.Count: Er
    ws.Sort.SortFields.Clear: Note: P ws.Sort.SortFields.Count: Er
    ws.Sort.Apply: Note
    P ws.Sort.SortFields(1).Key.Address: Er
    ws.Sort.SortFields.Add ws.Range("F1"): Note: ws.Sort.Apply: Note: P ws.Sort.SortFields.Count: Er
    ws.Sort.SortFields.Clear
    SheetsSort = Done()
End Function

' A sort as Excel records it, and the same with a list of its own and by colour.
Public Function AsRecorded() As String
    Dim ws As Worksheet, i As Long, f As Object
    On Error Resume Next
    Set ws = Fresh
    People ws
    ActiveWorkbook.Worksheets("Data").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("Data").Sort.SortFields.Add2 Key:=Range("B2:B6"), SortOn:=xlSortOnValues, Order:=xlAscending, CustomOrder:="Ulm,Bonn,Kiel", DataOption:=xlSortNormal
    ActiveWorkbook.Worksheets("Data").Sort.SortFields.Add2 Key:=Range("A2:A6"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("Data").Sort
        .SetRange Range("A1:D6")
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    Note
    P Names(ws.Range("A1:A6")): Er
    P Application.CustomListCount: Er
    ws.Range("A3").Interior.Color = vbYellow: ws.Range("A5").Interior.Color = vbRed: ws.Range("A6").Font.Color = vbBlue
    ws.Sort.SortFields.Clear
    Set f = ws.Sort.SortFields.Add(ws.Range("A2:A6"), xlSortOnCellColor, xlAscending)
    f.SortOnValue.Color = vbRed: Note: P f.SortOnValue.Color: Er: P TypeName(f.SortOnValue): Er
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    f.Order = xlDescending: ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Sort.SortFields.Clear
    ws.Sort.SortFields.Add(ws.Range("A2:A6"), xlSortOnFontColor, xlAscending).SortOnValue.Color = vbBlue: Note
    ws.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    ws.Range("A1:D6").Sort ws.Range("A1"), xlAscending, Header:=xlYes
    P ws.Sort.SortFields.Count: Er: P ws.Sort.Rng.Address: Er
    AsRecorded = Done()
End Function

Public Function OfFiltersAndTables() As String
    Dim ws As Worksheet, lo As ListObject
    On Error Resume Next
    Set ws = Fresh
    People ws
    ws.Range("A1").AutoFilter
    P ws.AutoFilter.Sort.SortFields.Count: Er: P ws.AutoFilter.Sort.Rng.Address: Er: P ws.AutoFilter.Sort.Header: Er
    ws.AutoFilter.Sort.SortFields.Add Key:=ws.Range("A1"), Order:=xlAscending: Note
    ws.AutoFilter.Sort.Header = xlYes: Note: ws.AutoFilter.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    P ws.Sort.SortFields.Count: Er: P ws.AutoFilter.Sort.SortFields.Count: Er
    ws.AutoFilterMode = False
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:D6"), , xlYes)
    P lo.Sort.SortFields.Count: Er: P lo.Sort.Rng.Address: Er: P lo.Sort.Header: Er
    lo.Sort.SortFields.Add2 Key:=lo.ListColumns("Age").DataBodyRange, Order:=xlDescending: Note
    lo.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    lo.Sort.SortFields.Clear: lo.Sort.SortFields.Add2 Key:=lo.ListColumns("Name").Range, Order:=xlAscending: Note
    lo.Sort.Apply: Note: P Names(ws.Range("A1:A6")): Er
    lo.Range.Sort Key1:=lo.ListColumns(2).Range, Order1:=xlAscending, Header:=xlYes: Note: P Names(ws.Range("A1:A6")): Er
    P lo.Sort.SortFields.Count: Er
    lo.DataBodyRange.Sort Key1:=ws.Range("C2"), Order1:=xlAscending, Header:=xlNo: Note: P Names(ws.Range("A1:A6")): Er
    OfFiltersAndTables = Done()
End Function
