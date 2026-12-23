' Pivot tables and slicers: what the recorder writes, what fields, items and cells answer, old ways, filters, calculated fields, errors.
Option Explicit

Private Sub Fill(ws As Worksheet)
    Dim r As Long
    ws.Range("A1:F1").Value = Array("Region", "Rep", "Year", "Amount", "Units", "Day")
    For r = 0 To 23
        ws.Cells(r + 2, 1).Value = Array("East", "West", "North")(r Mod 3)
        ws.Cells(r + 2, 2).Value = Array("Ann", "Bob", "Cid", "Dan")(r Mod 4)
        ws.Cells(r + 2, 3).Value = 2023 + (r \ 12)
        ws.Cells(r + 2, 4).Value = 100 + r * 10
        ws.Cells(r + 2, 5).Value = 1 + r Mod 5
        ws.Cells(r + 2, 6).Value = DateSerial(2024, 1 + r, 5)
    Next
End Sub

Private Function Table(Optional full As Boolean = True) As PivotTable
    Dim ws As Worksheet, pt As PivotTable
    Set ws = Fresh
    Fill ws
    Set pt = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="Data!R1C1:R25C6", Version:=8).CreatePivotTable(TableDestination:="Data!R5C9", TableName:="PT", DefaultVersion:=8)
    If full Then
        pt.PivotFields("Region").Orientation = xlRowField
        pt.PivotFields("Rep").Orientation = xlRowField
        pt.PivotFields("Year").Orientation = xlColumnField
        pt.AddDataField pt.PivotFields("Amount"), "Sum of Amount", xlSum
    End If
    Set Table = pt
End Function

Private Sub Look(pt As PivotTable)
    Dim r As Long, k As Long, s As String
    T pt.TableRange1.Address(0, 0) & " " & pt.TableRange2.Address(0, 0)
    For r = 1 To pt.TableRange2.Rows.Count
        s = ""
        For k = 1 To pt.TableRange2.Columns.Count
            s = s & pt.TableRange2.Cells(r, k).Text & ";"
        Next
        T s
    Next
End Sub

Function Facts() As String
    Dim pt As PivotTable, f As Object, c As PivotCache
    On Error Resume Next
    Set pt = Table(False)
    Ps pt.Name, pt.TableRange1.Address(0, 0), pt.TableRange2.Address(0, 0), pt.PivotFields.Count, pt.RowFields.Count, pt.DataFields.Count, pt.VisibleFields.Count, pt.HiddenFields.Count
    P pt.DataBodyRange.Address: Er
    P pt.RowRange.Address: Er
    P pt.ColumnRange.Address: Er
    P pt.PageRange.Address: Er
    Set pt = Table
    Q pt, "Name", "Value", "SourceData", "Version", "CacheIndex", "Location", "GrandTotalName", "RefreshName_", "TableStyle2", "DisplayFieldCaptions", "RowGrand", "ColumnGrand", "HasAutoFormat"
    Q pt, "DisplayErrorString", "DisplayNullString", "ErrorString", "NullString", "MergeLabels", "PageFieldOrder", "PageFieldWrapCount", "PreserveFormatting", "SaveData", "PrintTitles", "RepeatItemsOnEachPrintedPage"
    Q pt, "TotalsAnnotation", "CompactRowIndent", "InGridDropZones", "DisplayMemberPropertyTooltips", "DisplayContextTooltips", "ShowDrillIndicators", "PrintDrillIndicators", "AllowMultipleFilters", "SortUsingCustomLists"
    Q pt, "FieldListSortAscending", "ShowValuesRow", "CalculatedMembersInFilters", "EnableDrilldown", "EnableFieldList", "EnableFieldDialog", "EnableWizard", "EnableWriteback", "DisplayEmptyRow", "DisplayEmptyColumn", "DisplayImmediateItems"
    Q pt, "SubtotalHiddenPageItems", "VisualTotals", "ViewCalculatedMembers", "ManualUpdate", "MDX", "SmallGrid", "CompactLayoutRowHeader", "CompactLayoutColumnHeader", "AlternativeText", "Summary", "Tag", "VacatedStyle", "ShowTableStyleRowStripes"
    Q pt, "ShowTableStyleRowHeaders", "ShowTableStyleColumnHeaders", "ShowTableStyleColumnStripes", "ShowTableStyleLastColumn", "PivotSelection", "SelectionMode", "Hidden", "ChangeList", "LayoutRowDefault", "ShowPageMultipleItemLabel"
    Q pt, "TableRange1", "TableRange2", "DataBodyRange", "DataLabelRange", "RowRange", "ColumnRange", "PageRange", "PageRangeCells"
    Set c = pt.PivotCache
    Q c, "Index", "RecordCount", "SourceType", "SourceData", "Version", "MissingItemsLimit", "RefreshOnFileOpen", "EnableRefresh", "BackgroundQuery", "OLAP", "OptimizeCache", "SavePassword", "CommandText", "Connection", "IsConnected", "RefreshPeriod", "UpgradeOnRefresh"
    For Each f In pt.PivotFields
        Q f, "Name", "SourceName", "Caption", "Value", "Orientation", "Position", "DataType", "Function", "NumberFormat", "TotalLevels", "ShowDetail", "DragToRow", "LayoutForm", "LayoutSubtotalLocation", "LayoutBlankLine", "LayoutCompactRow", "SubtotalName", "ShowAllItems", "AutoSortOrder", "AutoSortField", "IsCalculated", "MemberPropertyCaption"
        P f.PivotItems.Count: Er
    Next
    Set f = pt.DataFields(1)
    Q f, "Name", "SourceName", "Caption", "Value", "Orientation", "Position", "DataType", "Function", "NumberFormat", "Calculation", "BaseField", "BaseItem", "SubtotalName", "TotalLevels"
    P f.PivotItems.Count: Er
    Set f = pt.DataPivotField
    Q f, "Name", "SourceName", "Caption", "Value", "Orientation", "Position", "DataType"
    P f.PivotItems.Count: Er
    P pt.PivotFields("Data").Name: Er
    P pt.PivotFields("Daten").Name: Er
    P pt.PivotFields("Werte").Name: Er
    P pt.PivotFields("Sum of Amount").Name: Er
    P pt.PivotFields(6).Name: Er
    P pt.PivotFields(7).Name: Er
    P pt.PivotFields(8).Name: Er
    Facts = Done
End Function

Function Items() As String
    Dim pt As PivotTable, i As PivotItem, f As PivotField
    On Error Resume Next
    Set pt = Table
    Look pt
    Set f = pt.PivotFields("Region")
    For Each i In f.PivotItems
        Q i, "Name", "Value", "SourceName", "Caption", "Position", "Visible", "ShowDetail", "DrilledDown", "RecordCount", "IsCalculated", "Formula", "StandardFormula", "ParentShowDetail"
        Q i, "LabelRange", "DataRange"
    Next
    P pt.PivotFields("Year").PivotItems(1).Name: P pt.PivotFields("Year").PivotItems("2024").Position: Er
    P pt.PivotFields("Year").PivotItems(2024).Position: Er
    f.PivotItems("East").Visible = False: Er
    Look pt
    f.PivotItems("West").Visible = False: Er
    f.PivotItems("North").Visible = False: Er
    Ps f.VisibleItems.Count, f.HiddenItems.Count, f.PivotItems.Count, f.HiddenItems(1).Name, f.AllItemsVisible
    f.ClearAllFilters: Er
    f.PivotItems("West").Position = 1: Er
    Ps f.PivotItems(1).Name, f.PivotItems(2).Name, f.PivotItems(3).Name, f.AutoSortOrder
    f.PivotItems("West").Caption = "Far": Er
    Ps f.PivotItems(1).Name, f.PivotItems(1).SourceName, f.PivotItems("Far").Position
    P f.PivotItems("West").Name: Er
    f.PivotItems("Far").Name = "East": Er
    f.PivotItems("East").ShowDetail = False: Er
    Look pt
    P f.PivotItems("None").Name: Er
    P f.PivotItems(0).Name: Er
    P f.PivotItems(4).Name: Er
    Items = Done
End Function

Function Fields() As String
    Dim pt As PivotTable, f As PivotField, k As Long
    On Error Resume Next
    Set pt = Table
    pt.PivotFields("Region").Subtotals(1) = False: Er
    P pt.PivotFields("Region").Subtotals: Er
    P pt.PivotFields("Region").Subtotals(1): Er
    pt.PivotFields("Region").Subtotals = Array(False, True, False, True, False, False, False, False, False, False, False, False): Er
    P pt.PivotFields("Region").Subtotals: Er
    Look pt
    pt.PivotFields("Region").Subtotals(1) = True: Er
    P pt.PivotFields("Region").Subtotals: Er
    pt.PivotFields("Rep").AutoSort xlDescending, "Sum of Amount": Er
    Ps pt.PivotFields("Rep").AutoSortOrder, pt.PivotFields("Rep").AutoSortField, pt.PivotFields("Rep").PivotItems(1).Name
    pt.PivotFields("Rep").AutoShow xlAutomatic, xlTop, 2, "Sum of Amount": Er
    Ps pt.PivotFields("Rep").AutoShowType, pt.PivotFields("Rep").AutoShowRange, pt.PivotFields("Rep").AutoShowCount, pt.PivotFields("Rep").AutoShowField
    Look pt
    pt.PivotFields("Rep").AutoShow xlManual, xlTop, 2, "Sum of Amount": Er
    Set f = pt.PivotFields("Units")
    f.Orientation = xlDataField: Er
    Ps pt.DataFields.Count, pt.DataFields(2).Name, pt.DataFields(2).Function, pt.DataFields(2).Position, f.Name, f.Orientation
    pt.DataFields(2).Function = xlAverage: Er
    Ps pt.DataFields(2).Name, pt.DataFields(2).Caption, pt.DataFields(2).SourceName
    pt.DataFields(2).Name = "Units": Er
    pt.DataFields(2).Name = "Units ": Er
    Ps pt.DataFields(2).Name, pt.PivotFields("Units ").Function
    pt.DataFields(2).NumberFormat = "0.00": Er
    pt.DataFields(2).Position = 1: Er
    P pt.DataFields(1).Name
    Ps pt.DataPivotField.Orientation, pt.DataPivotField.Position, pt.ColumnFields.Count, pt.ColumnFields(1).Name, pt.ColumnFields(2).Name, pt.PivotFields.Count
    Look pt
    pt.DataPivotField.Orientation = xlRowField: Er
    pt.DataPivotField.Position = 1: Er
    Look pt
    pt.PivotFields("Sum of Amount").Orientation = xlHidden: Er
    P pt.DataFields.Count
    pt.DataFields(1).Calculation = xlPercentOfColumn: Er
    Ps pt.DataFields(1).Calculation, pt.DataFields(1).NumberFormat
    pt.PivotFields("Rep").Orientation = xlPageField: Er
    P pt.PivotFields("Rep").CurrentPage: Er
    P pt.PivotFields("Rep").CurrentPage.Name: Er
    pt.PivotFields("Rep").CurrentPage = "Bob": Er
    Ps pt.PivotFields("Rep").CurrentPage, pt.PivotFields("Rep").CurrentPage.Name, pt.PageFields.Count, pt.PivotFields("Rep").PivotItems("Ann").Visible, pt.PivotFields("Rep").EnableMultiplePageItems
    Look pt
    pt.PivotFields("Rep").CurrentPage = "Nobody": Er
    pt.PivotFields("Rep").CurrentPage = "(All)": Er
    P pt.PivotFields("Rep").CurrentPage: Er
    pt.PivotFields("Rep").EnableMultiplePageItems = True: Er
    pt.PivotFields("Rep").PivotItems("Ann").Visible = False: Er
    P pt.PivotFields("Rep").CurrentPage: Er
    Look pt
    P pt.PivotFields("Region").CurrentPage: Er
    pt.PivotFields("Region").Position = 9: Er
    pt.PivotFields("Region").Orientation = 7: Er
    pt.PivotFields("Region").Name = "Where": Er
    Ps pt.PivotFields("Where").SourceName, pt.PivotFields("Region").Name
    pt.PivotFields("Where").Name = "Year": Er
    pt.PivotFields("Nothing").Orientation = xlRowField: Er
    P ActiveSheet.PivotTables("None").Name: Er
    P ActiveSheet.PivotTables(2).Name: Er
    P Worksheets("Sheet1").PivotTables.Count
    P Worksheets("Sheet1").PivotTables(1).Name: Er
    Fields = Done
End Function

Function Cells_() As String
    Dim pt As PivotTable, c As Range, s As String, n As Long
    On Error Resume Next
    Set pt = Table
    pt.PivotFields("Units").Orientation = xlDataField
    pt.PivotFields("Day").Orientation = xlPageField
    pt.PivotFields("Rep").Subtotals(1) = True
    pt.PivotFields("Region").PivotItems("West").ShowDetail = False
    Look pt
    For Each c In pt.TableRange2.Cells
        s = c.Address(0, 0)
        s = s & " " & c.PivotCell.PivotCellType: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.PivotField.Name: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.PivotItem.Name: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.LocationInTable: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.PivotCell.DataField.Name: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.PivotCell.RowItems.Count: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        s = s & " " & c.PivotCell.ColumnItems.Count: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
        T s
        n = n + 1
        If n > 70 Then Exit For
    Next
    P pt.TableRange1.Cells(1, 1).Offset(-4, 0).PivotTable.Name: Er
    P pt.GetPivotData("Sum of Amount", "Region", "East", "Year", 2023).Address(0, 0): Er
    P pt.GetPivotData("Sum of Amount").Address(0, 0): Er
    P pt.GetPivotData("Amount", "Region", "East").Value: Er
    P pt.GetPivotData("Sum of Amount", "Region", "None").Value: Er
    P pt.GetData("East 2023"): Er
    Cells_ = Done
End Function

Private Sub Labels(pt As PivotTable)
    Dim c As Range, s As String
    For Each c In pt.TableRange1.Cells
        If Intersect(c, pt.DataBodyRange) Is Nothing Then
            On Error Resume Next
            s = c.Address(0, 0) & " """ & c.Text & """"
            s = s & " " & c.PivotCell.PivotCellType: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
            s = s & " " & c.PivotField.Name: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
            s = s & " " & c.PivotItem.Name: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
            s = s & " " & c.LocationInTable: If Err.Number Then s = s & " E" & Err.Number: Err.Clear
            T s
        End If
    Next
End Sub

Function Tabular() As String
    Dim pt As PivotTable
    On Error Resume Next
    Set pt = Table
    pt.RowAxisLayout xlTabularRow
    pt.PivotFields("West").Name = "x": Er
    pt.PivotFields("Rep").PivotItems("Dan").Visible = False
    pt.PivotFields("Rep").PivotItems("Cid").Visible = False
    pt.PivotFields("Region").PivotItems("West").Visible = False
    pt.PivotFields("Region").LayoutBlankLine = True
    Labels pt
    pt.PivotFields("Region").Subtotals = Array(False, True, False, True, False, False, False, False, False, False, False, False)
    pt.PivotFields("Region").LayoutBlankLine = False
    Labels pt
    pt.RowAxisLayout xlCompactRow
    Labels pt
    Tabular = Done
End Function

Function Places() As String
    Dim pt As PivotTable, k As Long, m As Long
    On Error Resume Next
    For m = 1 To 2
        For k = 0 To 2
            Set pt = Table
            pt.PivotFields("Rep").PivotItems("Dan").Visible = False
            pt.PivotFields("Rep").PivotItems("Cid").Visible = False
            pt.RowAxisLayout k: Er
            Ps k, m, pt.PivotFields("Region").LayoutForm, pt.PivotFields("Region").LayoutSubtotalLocation, pt.PivotFields("Region").LayoutCompactRow
            pt.SubtotalLocation m: Er
            Ps pt.PivotFields("Region").LayoutForm, pt.PivotFields("Region").LayoutSubtotalLocation, pt.PivotFields("Region").LayoutCompactRow
            T pt.TableRange1.Address(0, 0)
            pt.RowAxisLayout (k + 1) Mod 3: Er
            Ps pt.PivotFields("Region").LayoutForm, pt.PivotFields("Region").LayoutSubtotalLocation, pt.TableRange1.Address(0, 0)
        Next
    Next
    Places = Done
End Function

Function Versions() As String
    Dim ws As Worksheet, k As Long, pt As PivotTable
    On Error Resume Next
    For k = 1 To 6
        Set ws = Fresh
        Fill ws
        Set pt = Nothing
        Select Case k
            Case 1: Set pt = ThisWorkbook.PivotCaches.Add(xlDatabase, ws.Range("A1:F25")).CreatePivotTable(ws.Range("I5"), "A")
            Case 2: Set pt = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:F25")).CreatePivotTable(ws.Range("I5"), "A")
            Case 3: Set pt = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:F25"), 3).CreatePivotTable(ws.Range("I5"), "A")
            Case 4: Set pt = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:F25"), 1).CreatePivotTable(ws.Range("I5"), "A")
            Case 5: Set pt = ws.PivotTables.Add(ThisWorkbook.PivotCaches.Add(xlDatabase, ws.Range("A1:F25")), ws.Range("I5"), "A")
            Case 6: Set pt = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:F25"), 8).CreatePivotTable(ws.Range("I5"), "A", , 6)
        End Select
        Er
        pt.PivotFields("Region").Orientation = xlRowField
        pt.PivotFields("Rep").Orientation = xlRowField
        pt.AddDataField pt.PivotFields("Amount")
        pt.AddDataField pt.PivotFields("Units")
        Ps k, pt.Version, pt.PivotCache.Version, pt.InGridDropZones, pt.DisplayFieldCaptions, Len(pt.TableStyle2), pt.PivotFields("Region").LayoutForm, pt.PivotFields("Region").LayoutCompactRow, pt.TableRange1.Address(0, 0), pt.DataPivotField.Name
    Next
    P pt.PivotFields("Values").Name: Er
    pt.PivotFields("Region").PivotFilters.Add2 xlCaptionEquals, , "Nobody": Er
    pt.PivotFields("Region").PivotFilters.Add2 xlCaptionBeginsWith, , "Z": Er
    Ps pt.PivotFields("Region").PivotFilters.Count, pt.TableRange1.Address(0, 0)
    Versions = Done
End Function

Function Older() As String
    Dim pt As PivotTable, ws As Worksheet, f As PivotField
    On Error Resume Next
    Set ws = Fresh
    Fill ws
    Set pt = ThisWorkbook.PivotCaches.Add(SourceType:=xlDatabase, SourceData:=ws.Range("A1:F25")).CreatePivotTable(TableDestination:=ws.Range("I5"), TableName:="Old", DefaultVersion:=xlPivotTableVersion10): Er
    Q pt, "Version", "Name", "DisplayFieldCaptions", "InGridDropZones", "TableStyle2", "ShowDrillIndicators"
    pt.AddFields RowFields:=Array("Region", "Data"), ColumnFields:="Year", PageFields:="Rep": Er
    With pt.PivotFields("Amount")
        .Orientation = xlDataField: Er
        Ps .Name, .Function, .Position
        .Function = xlSum: Er
        .Name = "Revenue": Er
    End With
    With pt.PivotFields("Units")
        .Orientation = xlDataField: Er
        .Function = xlCount: Er
        .Position = 2: Er
        .Name = "Number": Er
    End With
    Look pt
    P pt.DataPivotField.Name: Er
    P pt.PivotFields("Data").Name: Er
    P pt.PivotFields("Daten").Name: Er
    P pt.PivotFields("Werte").Name: Er
    pt.PivotFields("Region").AutoShow xlAutomatic, xlTop, 2, "Revenue": Er
    Ps pt.PivotFields("Region").AutoShowType, pt.PivotFields("Region").AutoShowRange, pt.PivotFields("Region").AutoShowCount, pt.PivotFields("Region").AutoShowField
    Look pt
    pt.PivotFields("Region").AutoShow xlManual, xlTop, 2, "Revenue": Er
    pt.PivotFields("Data").Orientation = xlColumnField: Er
    pt.AddFields "Rep": Er
    Look pt
    pt.CalculatedFields.Add "Price", "=Amount/Units", True: Er
    pt.PivotFields("Price").Orientation = xlDataField: Er
    Ps pt.CalculatedFields.Count, pt.CalculatedFields.Item(1).Name, pt.CalculatedFields.Item(1).Formula, pt.PivotFields("Price").IsCalculated, pt.DataFields(3).Name, pt.PivotFields.Count
    pt.CalculatedFields.Item("Price").Formula = "=Amount*2": Er
    P pt.CalculatedFields.Item(1).Formula
    pt.CalculatedFields.Add "Price", "=Units", True: Er
    pt.CalculatedFields.Add "Bad", "=Foo+1", True: Er
    pt.PivotFields("Rep").CalculatedItems.Add "Two", "=Ann+Bob", True: Er
    Ps pt.PivotFields("Rep").PivotItems.Count, pt.PivotFields("Rep").CalculatedItems.Count, pt.PivotFields("Rep").PivotItems("Two").Formula
    Look pt
    pt.PivotFields("Price").Delete: Er
    ws.Range("D2").Value = 1000
    pt.PivotCache.Refresh: Er
    P pt.RefreshTable: Er
    pt.TableRange2.Clear: Er
    P ws.PivotTables.Count
    Set pt = ws.PivotTableWizard(xlDatabase, ws.Range("A1:F25"), ws.Range("I5"), "Wiz"): Er
    Ps pt.Name, pt.Version, pt.TableRange1.Address(0, 0)
    Older = Done
End Function

Function Filters() As String
    Dim pt As PivotTable, k As Long, i As PivotFilter
    On Error Resume Next
    Set pt = Table
    pt.PivotFields("Rep").PivotFilters.Add2 xlCaptionBeginsWith, , "D": Er
    Set i = pt.PivotFields("Rep").PivotFilters(1)
    Q i, "Active", "FilterType", "Order", "Name", "Description", "Value1", "Value2", "IsMemberPropertyFilter"
    P i.PivotField.Name: Er
    P i.DataField.Name: Er
    Look pt
    pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er
    Ps pt.PivotFields("Rep").PivotFilters.Count, pt.ActiveFilters.Count, pt.PivotFields("Rep").PivotFilters(1).FilterType
    Look pt
    pt.PivotFields("Rep").ClearValueFilters: Er
    pt.PivotFields("Rep").PivotFilters.Add2 xlTopCount, pt.DataFields(1), 1: Er
    Look pt
    pt.PivotFields("Rep").PivotFilters.Add2 xlCaptionEquals, , "Nobody": Er
    Look pt
    pt.ClearAllFilters: Er
    Ps pt.ActiveFilters.Count, pt.PivotFields("Rep").AllItemsVisible
    pt.RowAxisLayout xlTabularRow: Er
    pt.RepeatAllLabels xlRepeatLabels: Er
    pt.SubtotalLocation xlAtBottom: Er
    Look pt
    pt.RowAxisLayout xlOutlineRow: Er
    pt.PivotFields("Region").LayoutBlankLine = True: Er
    Look pt
    pt.ClearTable: Er
    Look pt
    Filters = Done
End Function

Function Slicing() As String
    Dim pt As PivotTable, c As SlicerCache, s As Slicer, i As SlicerItem
    On Error Resume Next
    Set pt = Table
    Set s = ThisWorkbook.SlicerCaches.Add2(pt, "Region").Slicers.Add(ActiveSheet, , "Region", "Region", 200, 50, 144, 194.25): Er
    Set c = ThisWorkbook.SlicerCaches(1)
    Q c, "Name", "Index", "SourceName", "OLAP", "List", "SourceType", "SlicerCacheType", "CrossFilterType", "SortItems", "SortUsingCustomLists", "ShowAllItems", "FilterCleared", "RequireManualUpdate", "VisibleSlicerItemsList"
    Q s, "Name", "Caption", "Left", "Top", "Width", "Height", "RowHeight", "ColumnWidth", "NumberOfColumns", "DisplayHeader", "Locked", "DisableMoveResizeUI", "Style", "SlicerCacheType"
    Ps s.Shape.Name, s.Shape.Type, s.Shape.AutoShapeType, TypeName(s.Parent), TypeName(c.Parent), c.SlicerItems.Count, c.VisibleSlicerItems.Count
    P s.Style.Name: Er
    c.SlicerItems("East").Selected = False: Er
    For Each i In c.SlicerItems
        Q i, "Name", "Caption", "Value", "SourceName", "SourceNameStandard", "Selected", "HasData"
    Next
    Ps c.FilterCleared, c.VisibleSlicerItems.Count, pt.TableRange1.Address(0, 0)
    c.SlicerItems("West").Selected = False: Er
    c.SlicerItems("North").Selected = False: Er
    Ps c.FilterCleared, c.VisibleSlicerItems.Count
    P c.SlicerItems("None").Selected: Er
    P c.SlicerItems(9).Selected: Er
    c.ClearManualFilter: Er
    Set s = ThisWorkbook.SlicerCaches.Add2(pt, "Day", , xlTimeline).Slicers.Add(ActiveSheet, , "Day", "Day", 200, 250, 262.5, 108): Er
    Set c = s.SlicerCache
    Q c, "Name", "Index", "SourceName", "SlicerCacheType", "FilterCleared"
    Q s, "Name", "Caption", "Left", "Top", "Width", "Height", "Style", "DisplayHeader"
    P c.SlicerItems.Count: Er
    P c.TimelineState.StartDate: Er
    P c.TimelineState.FilterType: Er
    Ps c.TimelineState.SetFilterDateRange("2024-02-01", "2024-04-30"), c.TimelineState.SetFilterDateRange("2024-04-30", "2024-02-01"), c.TimelineState.SetFilterDateRange("x", "y"): Er
    Q c.TimelineState, "StartDate", "EndDate", "FilterType", "FilterValue1", "FilterValue2", "SingleRangeFilterState"
    Q s.TimelineViewState, "Level", "ShowHeader", "ShowSelectionLabel", "ShowTimeLevel", "ShowHorizontalScrollbar"
    P pt.GetPivotData("Sum of Amount").Value: Er
    Ps pt.Slicers.Count, ThisWorkbook.SlicerCaches.Count, TypeName(ThisWorkbook.DefaultSlicerStyle), TypeName(ThisWorkbook.DefaultTimelineStyle)
    P ThisWorkbook.SlicerCaches("None").Name: Er
    P ThisWorkbook.SlicerCaches(3).Name: Er
    c.Delete: Er
    P ThisWorkbook.SlicerCaches.Count
    Slicing = Done
End Function
