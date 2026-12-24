' What 16-rest left open about the data model: how measures are shown by each format, what a cube field and its pivot field say, slicers over the model, what the cache says.
Option Explicit

Private Function Filled() As Worksheet
    Dim r As Long
    Set Filled = Fresh
    Filled.Range("A1:C1").Value = Array("Region", "Units", "Price")
    For r = 0 To 5
        Filled.Cells(r + 2, 1).Value = Array("East", "West", "North")(r Mod 3)
        Filled.Cells(r + 2, 2).Value = r + 1
        Filled.Cells(r + 2, 3).Value = 1.5 * (r + 1)
    Next
    Filled.ListObjects.Add(xlSrcRange, Filled.Range("A1:C7"), , xlYes).Name = "Sales"
    ThisWorkbook.Connections.Add2 "WorksheetConnection_Sales", "", "WORKSHEET;" & ThisWorkbook.FullName, ThisWorkbook.name & "!Sales", 7, True, False
End Function

Private Function Table(ws As Worksheet, name As String) As PivotTable
    Set Table = ThisWorkbook.PivotCaches.Create(xlExternal, ThisWorkbook.Connections("ThisWorkbookDataModel"), 8).CreatePivotTable("Data!R3C12", name, , 8)
End Function

Private Sub Measured(pt As PivotTable, name As String, f As Object, formula As String)
    Dim m As Model, x As ModelMeasure
    On Error Resume Next
    Set m = ThisWorkbook.Model
    Set x = m.ModelMeasures.Add(name, m.ModelTables(1), formula, f): T name: Er
    If x Is Nothing Then Exit Sub
    T TypeName(x.FormatInformation): Er
    pt.AddDataField pt.CubeFields("[Measures].[" & name & "]"): Er
    Ps pt.DataBodyRange.Cells(1, pt.DataFields.Count).NumberFormat, pt.DataBodyRange.Cells(1, pt.DataFields.Count).Text: Er
End Sub

Function Shown_By_Formats() As String
    Dim m As Model, pt As PivotTable
    On Error Resume Next
    Set pt = Table(Filled, "Shown"): Er
    Set m = ThisWorkbook.Model
    Measured pt, "General", m.ModelFormatGeneral, "SUM(Sales[Price])*1000"
    Measured pt, "Date", m.ModelFormatDate, "SUM(Sales[Price])*1000"
    Measured pt, "DateGiven", m.ModelFormatDate("dd.mm.yyyy"), "SUM(Sales[Price])*1000"
    Measured pt, "Decimal", m.ModelFormatDecimalNumber, "SUM(Sales[Price])*1000"
    Measured pt, "DecimalTwo", m.ModelFormatDecimalNumber(True, 2), "SUM(Sales[Price])*1000"
    Measured pt, "DecimalThree", m.ModelFormatDecimalNumber(False, 3), "SUM(Sales[Price])*1000"
    Measured pt, "Whole", m.ModelFormatWholeNumber, "SUM(Sales[Price])*1000"
    Measured pt, "WholeThousands", m.ModelFormatWholeNumber(True), "SUM(Sales[Price])*1000"
    Measured pt, "Percent", m.ModelFormatPercentageNumber, "SUM(Sales[Price])*1000"
    Measured pt, "PercentTwo", m.ModelFormatPercentageNumber(True, 2), "SUM(Sales[Price])*1000"
    Measured pt, "PercentThree", m.ModelFormatPercentageNumber(False, 3), "SUM(Sales[Price])*1000"
    Measured pt, "Scientific", m.ModelFormatScientificNumber, "SUM(Sales[Price])*1000"
    Measured pt, "ScientificTwo", m.ModelFormatScientificNumber(2), "SUM(Sales[Price])*1000"
    Measured pt, "Money", m.ModelFormatCurrency, "SUM(Sales[Price])*1000"
    Measured pt, "MoneyTwo", m.ModelFormatCurrency("Default", 2), "SUM(Sales[Price])*1000"
    Measured pt, "MoneyEuro", m.ModelFormatCurrency(ChrW(8364), 2), "SUM(Sales[Price])*1000"
    Measured pt, "MoneyCode", m.ModelFormatCurrency("EUR", 2), "SUM(Sales[Price])*1000"
    Measured pt, "Truth", m.ModelFormatBoolean, "SUM(Sales[Price])>1"
    Measured pt, "Equals", m.ModelFormatGeneral, "=SUM(Sales[Price])"
    Shown_By_Formats = Done
End Function

Function What_The_Table_Says() As String
    Dim pt As PivotTable
    On Error Resume Next
    Set pt = Table(Filled, "Says"): Er
    Q pt, "CubeFields", "DisplayEmptyRow", "DisplayEmptyColumn", "ViewCalculatedMembers", "MDX", "VisualTotals", "DisplayImmediateItems", "SourceData", "SaveData", "Version"
    Q pt.PivotCache, "SourceType", "OLAP", "CommandText", "CommandType", "Connection", "IsConnected", "MaintainConnection", "EnableRefresh", "RecordCount", "RefreshOnFileOpen", "BackgroundQuery", "QueryType", "Version", "SourceData"
    What_The_Table_Says = Done
End Function

Function What_Cube_Fields_Say() As String
    Dim pt As PivotTable, cf As CubeField
    On Error Resume Next
    Set pt = Table(Filled, "Says"): Er
    Set cf = pt.CubeFields("[Sales].[Region]"): Er
    Q cf, "AllItemsVisible", "Caption", "CubeFieldSubType", "CubeFieldType", "CurrentPageName", "DragToColumn", "DragToData", "DragToHide", "DragToPage", "DragToRow", "EnableMultiplePageItems", "FlattenHierarchies", _
        "HasMemberProperties", "HierarchizeDistinct", "IncludeNewItemsInFilter", "IsDate", "LayoutForm", "LayoutSubtotalLocation", "Name", "Orientation", "Position", "ShowInFieldList", "Value"
    P pt.CubeFields("[Sales].[None]").Name: Er: P pt.CubeFields("Region").Name: Er: P pt.CubeFields(99).Name: Er
    cf.Orientation = xlDataField: Er
    cf.CreatePivotFields: Er: P cf.PivotFields.Count: Er: P cf.PivotFields(1).Name: Er: P pt.PivotFields.Count: Er
    cf.Orientation = xlColumnField: Er: Ps cf.Orientation, cf.Position, pt.ColumnFields.Count, pt.TableRange1: Er
    Q cf, "AllItemsVisible", "CurrentPageName", "EnableMultiplePageItems", "HiddenLevels", "IncludeNewItemsInFilter", "LayoutForm", "LayoutSubtotalLocation", "Position"
    What_Cube_Fields_Say = Done
End Function

Function What_Fields_Say() As String
    Dim pt As PivotTable, pf As PivotField, i As Long
    On Error Resume Next
    Set pt = Table(Filled, "Says"): Er
    pt.CubeFields("[Sales].[Region]").Orientation = xlRowField: Er
    Set pf = pt.PivotFields("[Sales].[Region].[Region]"): Er
    Q pf, "Name", "Caption", "SourceName", "SourceCaption", "Value", "CubeField", "Hidden", "CurrentPageName", "HiddenItemsList", "VisibleItemsList", "PropertyOrder", "UseMemberPropertyAsCaption", "DisplayInReport", _
        "DisplayAsCaption", "DisplayAsTooltip", "AllItemsVisible", "AutoSortField", "EnableItemSelection"
    P pf.CubeField.Name: Er
    P pf.PivotItems.Count: Er
    For i = 1 To pf.PivotItems.Count
        Q pf.PivotItems(i), "Name", "Caption", "SourceName", "SourceNameStandard", "Value", "Visible", "Position"
    Next
    P pt.PivotFields("Region").Name: Er: P pt.PivotFields("[Sales].[Region]").Name: Er
    pf.HiddenItemsList = Array("[Sales].[Region].&[East]"): Er: P pf.HiddenItemsList: Er: P pf.VisibleItemsList: Er: P pt.CubeFields("[Sales].[Region]").AllItemsVisible: Er
    pf.ClearAllFilters: Er: P pt.CubeFields("[Sales].[Region]").AllItemsVisible: Er
    What_Fields_Say = Done
End Function

Function Filters_Of_Cubes() As String
    Dim ws As Worksheet, pt As PivotTable, cf As CubeField, pf As PivotField
    On Error Resume Next
    Set ws = Filled: Set pt = Table(ws, "Says"): Er
    Set cf = pt.CubeFields("[Sales].[Region]")
    cf.Orientation = xlPageField: Er: P cf.CurrentPageName: Er
    Set pf = pt.PivotFields("[Sales].[Region].[Region]"): Er: P pf.CurrentPageName: Er
    pf.CurrentPageName = "[Sales].[Region].&[West]": Er: Ps cf.CurrentPageName, pf.CurrentPageName, ws.Range("L1").Text, ws.Range("M1").Text: Er
    cf.EnableMultiplePageItems = True: Er: P cf.EnableMultiplePageItems: Er
    pf.VisibleItemsList = Array("[Sales].[Region].&[West]", "[Sales].[Region].&[North]"): Er: P pf.VisibleItemsList: Er: P ws.Range("M1").Text: Er
    cf.ClearManualFilter: Er
    cf.Orientation = xlHidden: Er: P pt.PivotFields.Count: Er
    Filters_Of_Cubes = Done
End Function

Function Measures_Of_Columns() As String
    Dim pt As PivotTable, cf As CubeField, k As Long
    On Error Resume Next
    Set pt = Table(Filled, "Says"): Er: k = pt.CubeFields.Count
    pt.AddDataField pt.CubeFields("[Sales].[Units]"), "Direct": Er
    Set cf = pt.CubeFields.GetMeasure("[Sales].[Units]", xlAverage): Er: Ps cf.Name, cf.Caption, pt.CubeFields.Count - k: Er
    Set cf = Nothing: Set cf = pt.CubeFields.GetMeasure("[Sales].[None]", xlSum): Er: P cf Is Nothing
    Set cf = pt.CubeFields.GetMeasure("[Sales].[Units]", xlMax, "Most"): Er
    cf.Orientation = xlDataField: Er: P pt.DataFields.Count: Er: P pt.DataFields(1).Name: Er: P pt.DataFields(1).Caption: Er: P pt.DataFields(1).Function: Er: P pt.DataFields(1).CubeField.Name: Er
    pt.DataFields(1).Caption = "Largest": Er: P pt.DataFields(1).Caption: Er: P pt.DataFields(1).Name: Er
    pt.DataFields(1).Function = xlMin: Er: P pt.DataFields(1).Name: Er
    cf.Orientation = xlRowField: Er
    Measures_Of_Columns = Done
End Function

Function Slicers_On_The_Model() As String
    Dim ws As Worksheet, pt As PivotTable, sc As SlicerCache, s As Slicer
    On Error Resume Next
    Set ws = Filled: Set pt = Table(ws, "Sliced"): Er
    pt.CubeFields("[Sales].[Region]").Orientation = xlRowField
    pt.AddDataField pt.CubeFields.GetMeasure("[Sales].[Units]", xlSum), "All": Er
    Set sc = ThisWorkbook.SlicerCaches.Add2(pt, "[Sales].[Region]"): Er
    Q sc, "Name", "OLAP", "SourceName", "SourceType", "SlicerCacheType", "CrossFilterType", "FilterCleared", "VisibleSlicerItemsList", "SlicerItems", "ShowAllItems", "SortItems", "RequireManualUpdate"
    P sc.SlicerCacheLevels.Count: Er
    Q sc.SlicerCacheLevels(1), "Name", "Count", "Ordinal", "CrossFilterType", "SortItems", "SlicerItems"
    P sc.SlicerCacheLevels(1).SlicerItems.Count: Er
    Q sc.SlicerCacheLevels(1).SlicerItems(1), "Name", "Caption", "SourceName", "SourceNameStandard", "Selected", "HasData", "Value"
    Set s = sc.Slicers.Add(ws, "[Sales].[Region].[Region]", "Regions", "Region", 10, 300, 100, 120): Er: Ps s.Name, s.Caption, s.SlicerCacheLevel.Name: Er
    sc.VisibleSlicerItemsList = Array("[Sales].[Region].&[East]"): Er: P sc.VisibleSlicerItemsList: Er: P sc.FilterCleared: Er: P pt.TableRange1: Er
    sc.ClearManualFilter: Er: P pt.TableRange1: Er
    sc.Delete: Er
    Slicers_On_The_Model = Done
End Function
