' Filters: Range.AutoFilter with all kinds of criteria, the AutoFilter object, advanced filters, taking duplicates out.
'== Questions
Option Explicit

Private Sub Goods(ws As Worksheet)
    ws.Range("A1:E1").Value = Array("Item", "Kind", "Price", "Day", "Stock")
    ws.Range("A2:E2").Value = Array("apple", "fruit", 1.5, DateSerial(2024, 1, 15), 10)
    ws.Range("A3:E3").Value = Array("pear", "fruit", 2, DateSerial(2024, 2, 1), 0)
    ws.Range("A4:E4").Value = Array("leek", "vegetable", 0.8, DateSerial(2024, 2, 20), 7)
    ws.Range("A5:E5").Value = Array("milk", "", 1.1, DateSerial(2023, 12, 31), 25)
    ws.Range("A6:E6").Value = Array("Apple pie", "cake", 3.5, DateSerial(2024, 3, 3), 2)
    ws.Range("A7:E7").Value = Array("bread", "bakery", 2.95, DateSerial(2024, 2, 1), 7)
End Sub

' The first column of the rows one sees.
Private Function Seen(ws As Worksheet, Optional last As Long = 7) As String
    Dim i As Long
    For i = 2 To last
        If Not ws.Rows(i).Hidden Then Seen = Seen & IIf(Len(Seen) > 0, " ", "") & CStr(ws.Cells(i, 1).Value)
    Next
End Function

Private Sub F(ws As Worksheet, field As Variant, one As Variant, Optional op As Variant, Optional two As Variant)
    On Error Resume Next
    Err.Clear
    If IsMissing(op) Then
        ws.Range("A1:E7").AutoFilter field, one
    ElseIf IsMissing(two) Then
        ws.Range("A1:E7").AutoFilter field, one, op
    Else
        ws.Range("A1:E7").AutoFilter field, one, op, two
    End If
    P Seen(ws): Er
    ws.Range("A1:E7").AutoFilter field
End Sub

Public Function Criteria() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    F ws, 1, "apple": Er
    F ws, 1, "=apple": Er
    F ws, 1, "a*": Er
    F ws, 1, "<>a*": Er
    F ws, 1, "=*e*": Er
    F ws, 1, "=?e*": Er
    F ws, 1, ">b": Er
    F ws, 1, "<m": Er
    F ws, 2, "=": Er
    F ws, 2, "<>": Er
    F ws, 2, "": Er
    F ws, 3, 2: Er
    F ws, 3, "2": Er
    F ws, 3, ">1.5": Er
    F ws, 3, ">=1.5": Er
    F ws, 3, "<1,5": Er
    F ws, 3, ">1", xlAnd, "<3": Er
    F ws, 3, "<1", xlOr, ">3": Er
    F ws, 3, "=1.5": Er
    F ws, 3, 1.5: Er
    F ws, 3, "1,5": Er
    F ws, 3, "<>2": Er
    F ws, 5, 0: Er
    F ws, 5, "0": Er
    F ws, 5, "7": Er
    F ws, 5, "=7", xlOr, "=2": Er
    F ws, 5, "3", xlTop10Items: Er
    F ws, 5, 2, xlBottom10Items: Er
    F ws, 5, "50", xlTop10Percent: Er
    F ws, 5, "34", xlBottom10Percent: Er
    F ws, 1, Array("apple", "milk"), xlFilterValues: Er
    F ws, 1, Array("pear"), xlFilterValues: Er
    F ws, 1, Array("nothing"), xlFilterValues: Er
    F ws, 2, Array("fruit", "="), xlFilterValues: Er
    F ws, 5, Array("7", "10"), xlFilterValues: Er
    F ws, 5, Array(7, 10), xlFilterValues: Er
    F ws, 3, Array("1,5", "2"), xlFilterValues: Er
    F ws, 3, Array("1.5", "2"), xlFilterValues: Er
    F ws, 3, xlFilterAboveAverage, xlFilterDynamic: Er
    F ws, 3, xlFilterBelowAverage, xlFilterDynamic: Er
    F ws, 4, xlFilterAllDatesInPeriodFebruray, xlFilterDynamic: Er
    F ws, 4, xlFilterAllDatesInPeriodQuarter1, xlFilterDynamic: Er
    Criteria = Done()
End Function

Public Function Dates() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    F ws, 4, DateSerial(2024, 2, 1): Er
    F ws, 4, "2/1/2024": Er
    F ws, 4, "=2/1/2024": Er
    F ws, 4, "1.2.2024": Er
    F ws, 4, "01.02.2024": Er
    F ws, 4, ">=2/1/2024": Er
    F ws, 4, ">=" & DateSerial(2024, 2, 1): Er
    F ws, 4, ">=" & CLng(DateSerial(2024, 2, 1)): Er
    F ws, 4, ">=" & CDbl(DateSerial(2024, 2, 1)), xlAnd, "<=" & CDbl(DateSerial(2024, 2, 29)): Er
    F ws, 4, ">=2024-02-01": Er
    F ws, 4, "45323": Er
    F ws, 4, 45323: Er
    F ws, 4, Array("2/1/2024", "2/20/2024"), xlFilterValues: Er
    F ws, 4, Array("01.02.2024"), xlFilterValues: Er
    Err.Clear
    ws.Range("A1:E7").AutoFilter Field:=4, Operator:=xlFilterValues, Criteria2:=Array(1, "2/1/2024"): Note: P Seen(ws): Er
    P ws.AutoFilter.Filters(4).On: Er: P ws.AutoFilter.Filters(4).Operator: Er: P ws.AutoFilter.Filters(4).Criteria1: Er: P ws.AutoFilter.Filters(4).Criteria2: Er
    ws.Range("A1:E7").AutoFilter 4
    ws.Range("A1:E7").AutoFilter Field:=4, Operator:=xlFilterValues, Criteria2:=Array(2, "1/15/2024", 0, "1/1/2023"): Note: P Seen(ws): Er
    ws.Range("A1:E7").AutoFilter 4
    ws.Range("D2:D7").NumberFormat = "mmm yyyy"
    F ws, 4, "Feb 2024": Er
    F ws, 4, Array("Feb 2024"), xlFilterValues: Er
    F ws, 4, "=Feb 2024": Er
    F ws, 4, "2/1/2024": Er
    Dates = Done()
End Function

Public Function TheObject() As String
    Dim ws As Worksheet, x As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    P ws.AutoFilterMode: Er: P ws.FilterMode: Er: P ws.AutoFilter: Er
    P ws.Range("A1:E7").AutoFilter: Er: P ws.AutoFilterMode: Er: P ws.FilterMode: Er: P ws.AutoFilter: Er: P ws.AutoFilter.Range.Address: Er: P ws.AutoFilter.Filters.Count: Er
    P ws.AutoFilter.FilterMode: Er
    For i = 1 To 6
        Set x = Nothing: Set x = ws.AutoFilter.Filters(i): P x.On: Er
    Next
    Err.Clear
    P ws.AutoFilter.Filters(1).Criteria1: Er: P ws.AutoFilter.Filters(1).Operator: Er: P ws.AutoFilter.Filters(1).Count: Er
    P ws.Range("A1:E7").AutoFilter(2, "fruit"): Er
    P ws.AutoFilter.Filters(2).On: Er: P ws.AutoFilter.Filters(2).Criteria1: Er: P ws.AutoFilter.Filters(2).Operator: Er: P ws.AutoFilter.Filters(2).Criteria2: Er: P ws.AutoFilter.Filters(2).Count: Er
    P ws.FilterMode: Er: P ws.AutoFilter.FilterMode: Er
    P ws.Range("A1:E7").AutoFilter(3, ">1", xlAnd, "<2"): Er: P Seen(ws): Er
    P ws.AutoFilter.Filters(3).Criteria1: Er: P ws.AutoFilter.Filters(3).Operator: Er: P ws.AutoFilter.Filters(3).Criteria2: Er: P ws.AutoFilter.Filters(3).Count: Er
    P ws.Range("A1:E7").SpecialCells(xlCellTypeVisible).Address: Er
    P ws.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count: Er
    ws.Range("C2").Value = 5: P Seen(ws): Er: ws.AutoFilter.ApplyFilter: Note: P Seen(ws): Er
    ws.AutoFilter.ShowAllData: Note: P Seen(ws): Er: P ws.AutoFilterMode: Er: P ws.FilterMode: Er
    ws.AutoFilter.ShowAllData: Note
    ws.ShowAllData: Note
    ws.Range("A1:E7").AutoFilter 1, "pear": ws.ShowAllData: Note: P Seen(ws): Er
    ws.AutoFilterMode = True: Note: P ws.AutoFilterMode: Er
    ws.AutoFilterMode = False: Note: P ws.AutoFilterMode: Er: P ws.AutoFilter Is Nothing: Er
    ws.AutoFilterMode = True: Note: P ws.AutoFilterMode: Er
    ws.AutoFilterMode = False: Note
    ws.Range("B3").AutoFilter: Note: P ws.AutoFilter.Range.Address: Er
    ws.Range("B3").AutoFilter: Note: P ws.AutoFilterMode: Er
    ws.Range("B3").AutoFilter 1, "pear": Note: P ws.AutoFilter.Range.Address: Er: P Seen(ws): Er
    ws.Range("B3").AutoFilter 1: Note: P Seen(ws): Er: P ws.AutoFilterMode: Er
    ws.Range("A1").AutoFilter 9, "pear": Note
    ws.Range("A1").AutoFilter 0, "pear": Note
    ws.Range("A1").AutoFilter "Kind", "fruit": Note: P Seen(ws): Er
    ws.Range("A1").AutoFilter Criteria1:="fruit": Note: P Seen(ws): Er: P ws.AutoFilterMode: Er
    ws.Range("H20").AutoFilter 1, "x": Note
    ws.AutoFilterMode = False
    ws.Range("H20").AutoFilter 1, "x": Note
    ws.Range("H20").AutoFilter: Note
    ws.Range("H20:J25").AutoFilter: Note: P ws.AutoFilterMode: Er
    ws.AutoFilterMode = False
    ws.Range("A1:B7").AutoFilter: Note: P ws.AutoFilter.Range.Address: Er: P ws.AutoFilter.Filters.Count: Er
    ws.Range("A1:E7").AutoFilter 5, "7": Note: P ws.AutoFilter.Range.Address: Er: P Seen(ws): Er
    ws.AutoFilterMode = False
    ws.Range("A:E").AutoFilter 1, "pear": Note: P ws.AutoFilter.Range.Address: Er: P Seen(ws): Er
    ws.AutoFilterMode = False
    ws.Rows(1).AutoFilter: Note: P ws.AutoFilter.Range.Address: Er
    ws.AutoFilterMode = False
    ws.Range("A1:E1").AutoFilter 2, "fruit": Note: P ws.AutoFilter.Range.Address: Er: P Seen(ws): Er
    TheObject = Done()
End Function

Public Function Working() As String
    Dim ws As Worksheet, r As Range, c As Range, n As Long
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    ws.Range("A1").CurrentRegion.AutoFilter Field:=2, Criteria1:="fruit"
    Set r = ws.AutoFilter.Range
    P r.Offset(1).Resize(r.Rows.Count - 1).SpecialCells(xlCellTypeVisible).Address: Er
    For Each c In r.Columns(3).Offset(1).Resize(r.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
        n = n + c.Value * 10
    Next
    P n: Er
    P Application.WorksheetFunction.Subtotal(109, ws.Range("E2:E7")): Er: P Application.WorksheetFunction.Subtotal(9, ws.Range("E2:E7")): Er
    r.Copy ws.Range("H1"): P Held(ws.Range("H1:L4")): Er
    r.Offset(1).Resize(r.Rows.Count - 1).EntireRow.Delete: Note
    P ws.AutoFilter.Range.Address: Er: ws.ShowAllData: Note: P Seen(ws): Er
    ws.Range("A1:E5").AutoFilter 5, ">5": P Seen(ws, 5): Er
    ws.Range("A2:A5").Value = "new": ws.AutoFilterMode = False: P Seen(ws, 5): Er
    ws.Range("A2:A5").SpecialCells(xlCellTypeVisible).ClearContents: P Held(ws.Range("A1:A5")): Er
    Working = Done()
End Function

Public Function Colours() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    ws.Range("A3").Interior.Color = RGB(255, 255, 0): ws.Range("A5").Interior.Color = RGB(255, 255, 0): ws.Range("A6").Font.Color = RGB(255, 0, 0)
    F ws, 1, RGB(255, 255, 0), xlFilterCellColor: Er
    F ws, 1, RGB(255, 0, 0), xlFilterFontColor: Er
    F ws, 1, RGB(1, 2, 3), xlFilterCellColor: Er
    ws.Range("A1:E7").AutoFilter Field:=1, Operator:=xlFilterNoFill: Note: P Seen(ws): Er
    ws.Range("A1:E7").AutoFilter Field:=1, Operator:=xlFilterAutomaticFontColor: Note: P Seen(ws): Er
    ws.Range("A1:E7").AutoFilter Field:=1, Criteria1:=RGB(255, 255, 0), Operator:=xlFilterCellColor
    P ws.AutoFilter.Filters(1).Operator: Er: P ws.AutoFilter.Filters(1).Criteria1: Er: P TypeName(ws.AutoFilter.Filters(1).Criteria1): Er: P ws.AutoFilter.Filters(1).Criteria1.Color: Er
    ws.Range("A1:E7").AutoFilter Field:=1, Criteria1:=Array("pear", "milk", "bread"), Operator:=xlFilterValues
    P ws.AutoFilter.Filters(1).Operator: Er: P ws.AutoFilter.Filters(1).Criteria1: Er: P ws.AutoFilter.Filters(1).Count: Er
    ws.Range("A1:E7").AutoFilter Field:=1, Criteria1:=Array("pear", "milk"), Operator:=xlFilterValues
    P ws.AutoFilter.Filters(1).Operator: Er: P ws.AutoFilter.Filters(1).Criteria1: Er: P ws.AutoFilter.Filters(1).Criteria2: Er: P ws.AutoFilter.Filters(1).Count: Er
    ws.Range("A1:E7").AutoFilter Field:=1
    ws.Range("A1:E7").AutoFilter Field:=5, Criteria1:="2", Operator:=xlTop10Items
    P ws.AutoFilter.Filters(5).Operator: Er: P ws.AutoFilter.Filters(5).Criteria1: Er: P ws.AutoFilter.Filters(5).Count: Er
    ws.Range("A1:E7").AutoFilter Field:=5, Criteria1:=xlFilterAboveAverage, Operator:=xlFilterDynamic
    P ws.AutoFilter.Filters(5).Operator: Er: P ws.AutoFilter.Filters(5).Criteria1: Er
    ws.Range("A1:E7").AutoFilter Field:=2, VisibleDropDown:=False: Note: P Seen(ws): Er
    Colours = Done()
End Function

Public Function Advanced() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Goods ws
    ws.Range("H1").Value = "Kind": ws.Range("H2").Value = "fruit"
    P ws.Range("A1:E7").AdvancedFilter(xlFilterInPlace, ws.Range("H1:H2")): Er: P Seen(ws): Er: P ws.FilterMode: Er: P ws.AutoFilterMode: Er
    ws.ShowAllData: Note: P Seen(ws): Er: P ws.FilterMode: Er
    ws.Range("H1:I1").Value = Array("Price", "Price"): ws.Range("H2:I2").Value = Array(">1", "<2")
    ws.Range("A1:E7").AdvancedFilter Action:=xlFilterCopy, CriteriaRange:=ws.Range("H1:I2"), CopyToRange:=ws.Range("K1"): Note: P Held(ws.Range("K1:O4")): Er
    ws.Range("K1:O9").Clear: ws.Range("K1:L1").Value = Array("Stock", "Item")
    ws.Range("A1:E7").AdvancedFilter xlFilterCopy, ws.Range("H1:I2"), ws.Range("K1:L1"): Note: P Held(ws.Range("K1:L4")): Er
    ws.Range("K1:O9").Clear
    ws.Range("B1:B7").AdvancedFilter xlFilterCopy, , ws.Range("K1"), True: Note: P Held(ws.Range("K1:K7")): Er
    ws.Range("K1:O9").Clear
    ws.Range("E1:E7").AdvancedFilter Action:=xlFilterInPlace, Unique:=True: Note: P Seen(ws): Er
    ws.ShowAllData
    ws.Range("H2:I3").Value = [{"=1.5","";"","=2"}]
    ws.Range("A1:E7").AdvancedFilter xlFilterInPlace, ws.Range("H1:I3"): Note: P Seen(ws): Er
    ws.ShowAllData
    ws.Range("H1:I9").Clear: ws.Range("H2").Formula = "=C2>AVERAGE($C$2:$C$7)"
    ws.Range("A1:E7").AdvancedFilter xlFilterInPlace, ws.Range("H1:H2"): Note: P Seen(ws): Er
    ws.ShowAllData
    ws.Range("H1").Value = "Item": ws.Range("H2").Value = "apple"
    ws.Range("A1:E7").AdvancedFilter xlFilterInPlace, ws.Range("H1:H2"): Note: P Seen(ws): Er
    ws.Range("H2").Value = "'=apple"
    ws.Range("A1:E7").AdvancedFilter xlFilterInPlace, ws.Range("H1:H2"): Note: P Seen(ws): Er
    ws.Range("H1").Value = "Nowhere"
    ws.Range("A1:E7").AdvancedFilter xlFilterInPlace, ws.Range("H1:H2"): Note: P Seen(ws): Er
    ws.Range("A1:E7").AdvancedFilter xlFilterCopy, ws.Range("H1:H2"): Note
    ws.Range("A1:E7").AdvancedFilter 7, ws.Range("H1:H2"): Note
    ws.ShowAllData
    ws.Range("A1").AdvancedFilter xlFilterInPlace, ws.Range("H1:H2"): Note
    P ws.Range("A1:E7").AdvancedFilter(xlFilterCopy, , ThisWorkbook.Worksheets("Sheet1").Range("A1")): Er
    ThisWorkbook.Worksheets("Sheet1").Cells.Clear
    Advanced = Done()
End Function

Public Function Duplicates() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:B7").Value = [{"n","k";1,"a";1,"b";2,"a";1,"a";2,"A";3,"c"}]
    ws.Range("A1:B7").RemoveDuplicates Array(1, 2), xlYes: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").RemoveDuplicates Columns:=1, Header:=xlYes: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").Value = [{"n","k";1,"a";1,"b";2,"a";1,"a";2,"A";3,"c"}]
    ws.Range("A1:B7").RemoveDuplicates Columns:=2, Header:=xlNo: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").Value = [{"n","k";1,"a";1,"b";2,"a";1,"a";2,"A";3,"c"}]
    ws.Range("A1:B7").RemoveDuplicates: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").RemoveDuplicates Columns:=2: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").Value = [{"n","k";1,"a";1,"b";2,"a";1,"a";2,"A";3,"c"}]
    ws.Range("A1:B7").RemoveDuplicates Columns:=2, Header:=xlGuess: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").RemoveDuplicates Columns:=3, Header:=xlYes: Note
    ws.Range("A1:B7").RemoveDuplicates Columns:=Array(1, 3), Header:=xlYes: Note
    ws.Range("A1").RemoveDuplicates Columns:=1, Header:=xlYes: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").Value = [{1,"a";1,"b";2,"a";1,"a";2,"A";3,"c";3,"c"}]
    ws.Range("A1").CurrentRegion.RemoveDuplicates Columns:=Array(1), Header:=xlNo: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("H1:H3").RemoveDuplicates 1, xlNo: Note
    Dim v As Variant
    v = Array(1, 2)
    ws.Range("A1:B7").Value = [{1,"a";1,"b";2,"a";1,"a";2,"A";3,"c";3,"c"}]
    ws.Range("A1:B7").RemoveDuplicates Columns:=v, Header:=xlNo: Note: P Held(ws.Range("A1:B7")): Er
    ws.Range("A1:B7").RemoveDuplicates Columns:=(v), Header:=xlNo: Note: P Held(ws.Range("A1:B7")): Er
    Duplicates = Done()
End Function
