' What the engine had before macros reached it: several windows, backgrounds, breaks of several sheets, circles, pictures put into cells, the data model and pivot tables over it.
Option Explicit

Private Function Painted(name As String) As String
    Dim f As Integer, b(0 To 245) As Byte, i As Long
    Painted = Environ("TEMP") & "\" & name
    b(0) = 66: b(1) = 77: b(2) = 246: b(10) = 54: b(14) = 40: b(18) = 8: b(22) = 8: b(26) = 1: b(28) = 24
    b(38) = 196: b(39) = 14: b(42) = 196: b(43) = 14
    For i = 54 To 245
        b(i) = (i * 7) And 255
    Next
    f = FreeFile
    Open Painted For Binary As #f
    Put #f, , b
    Close #f
End Function

Sub Cells_(ws As Worksheet, place As String)
    Dim c As Range, s As String
    For Each c In ws.Range(place).Cells
        s = s & Show(c.Value) & ";"
    Next
    T s
End Sub

Function Several_Windows() As String
    Dim w As Workbook, a As Window, b As Window, c As Window
    On Error Resume Next
    Set w = Workbooks.Add(xlWBATWorksheet)
    w.Sheets.Add
    w.Sheets(1).Activate
    Range("C7").Select
    Set a = ActiveWindow
    a.Zoom = 80: a.DisplayGridlines = False
    Set b = w.NewWindow: Er
    Ps b.Zoom, b.DisplayGridlines, b.ActiveCell, b.ActiveSheet.Index, a.WindowNumber, b.WindowNumber, a.Index, b.Index, b.ScrollRow, b.Visible
    b.Zoom = 60: Er: b.DisplayHeadings = False: Er: Ps a.Zoom, b.Zoom, a.DisplayHeadings, b.DisplayHeadings
    w.Sheets(2).Activate: Er: Ps a.ActiveSheet.Index, b.ActiveSheet.Index, w.ActiveSheet.Index
    Range("B2").Select: Er: Ps b.ActiveCell, a.ActiveCell
    a.Activate: Er: Ps w.ActiveSheet.Index, ActiveSheet.Index, ActiveWindow.WindowNumber, a.Index, b.Index
    Ps ActiveCell, a.ActiveCell, b.ActiveCell
    Ps w.Windows(1).WindowNumber, w.Windows(2).WindowNumber, Windows(1).WindowNumber
    Ps Replace(w.Windows(1).Caption, w.Name, "book"), Replace(w.Windows(2).Caption, w.Name, "book"), Windows(w.Name & ":2").WindowNumber: Er: P Windows(b.Caption).WindowNumber: Er
    Set c = a.NewWindow: Er: Ps w.Windows.Count, c.WindowNumber, ActiveWindow Is c, c.Zoom, c.ActiveSheet.Index
    b.Close: Er: Ps w.Windows.Count, a.WindowNumber, c.WindowNumber, Replace(c.Caption, w.Name, "book")
    c.View = xlPageBreakPreview: Er: Ps a.View, c.View
    a.Close: Er: Ps w.Windows.Count, c.WindowNumber, Replace(c.Caption, w.Name, "book"), c.View, c.ActiveSheet.Index
    P a.Zoom: Er
    c.Close False: Er: P w.Name: Er
    Several_Windows = Done
End Function

Function Breaks_Of_Sheets() As String
    Dim ws As Worksheet, wb As Workbook
    On Error Resume Next
    Set wb = ThisWorkbook
    Set ws = Fresh
    ws.Rows(5).PageBreak = xlPageBreakManual: ws.Columns(3).PageBreak = xlPageBreakManual: ws.Columns(6).PageBreak = xlPageBreakManual
    P wb.Worksheets.HPageBreaks: Er: P wb.Worksheets.VPageBreaks: Er: P wb.Worksheets.HPageBreaks.Count: Er: P wb.Sheets.VPageBreaks.Count: Er
    P wb.Worksheets(Array("Data", "Sheet1")).VPageBreaks.Count: Er: P wb.Worksheets(Array("Data")).VPageBreaks.Count: Er
    P wb.Worksheets.HPageBreaks.Parent: Er: P wb.Worksheets.HPageBreaks(1).Location: Er
    Breaks_Of_Sheets = Done
End Function

Function Behind() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.SetBackgroundPicture Painted("behind.bmp"): T "a": Er
    ws.SetBackgroundPicture Filename:=Painted("behind.bmp"): T "b": Er
    ws.SetBackgroundPicture Environ("TEMP") & "\none.bmp": T "c": Er
    ws.SetBackgroundPicture "": T "d": Er
    ws.SetBackgroundPicture "": T "e": Er
    Behind = Done
End Function

Function In_Cells() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddPicture(Painted("dots.bmp"), msoFalse, msoTrue, 60, 20, 20, 20)
    s.AlternativeText = "dots"
    s.PlacePictureInCell: Er: Ps ws.Shapes.Count, TypeName(ws.Range("B2").Value), ws.Range("B2").HasRichDataType, ws.Range("B2").Text, ws.Range("C2").Text
    P s.Name: Er
    ws.Shapes.AddShape(1, 10, 10, 20, 20).PlacePictureInCell: Er: P ws.Shapes.Count
    ws.Range("B2").PlacePictureOverCells: Er: Ps ws.Shapes.Count, ws.Shapes(2).AlternativeText, ws.Shapes(2).Left, ws.Shapes(2).Top, ws.Shapes(2).Width, ws.Range("B2").Text
    ws.Shapes.Range(Array(2)).PlacePictureInCell: Er: P ws.Shapes.Count
    In_Cells = Done
End Function

Function Circles() As String
    Dim ws As Worksheet, w2 As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("D3").Formula = "=C3+1": ws.Range("C3").Formula = "=D3": P ws.CircularReference: Er
    ws.Cells.Clear: P ws.CircularReference: Er
    ws.Range("A1").Formula = "=A1": P ws.CircularReference: Er
    ws.Range("F9").Formula = "=F9+1": P ws.CircularReference: Er
    ws.Range("A1").ClearContents: P ws.CircularReference: Er
    ws.Range("F9").ClearContents
    ws.Range("B1").Formula = "=B2": ws.Range("B2").Formula = "=B3": ws.Range("B3").Formula = "=SUM(B1:B2)": P ws.CircularReference: Er
    ws.Range("E1").Value = 5: P ws.CircularReference: Er
    ws.Range("B2").Formula = "=B3+0": P ws.CircularReference: Er
    ws.Range("B1").Formula = "=B2+0": P ws.CircularReference: Er
    ws.Cells.Clear
    Set w2 = ThisWorkbook.Worksheets("Sheet1")
    ws.Range("A5").Formula = "=Sheet1!A6": w2.Range("A6").Formula = "=Data!A5": P ws.CircularReference: Er: P w2.CircularReference: Er
    w2.Range("A6").ClearContents: P ws.CircularReference: Er: P w2.CircularReference: Er
    ws.Range("G1:G3").Formula = "=G2": P ws.CircularReference: Er
    ws.Range("G4").Formula = "=G1": P ws.CircularReference: Er
    ws.Calculate: P ws.CircularReference: Er: Application.CalculateFull: P ws.CircularReference: Er
    ws.Cells.Clear
    Circles = Done
End Function

Private Function Filled() As Worksheet
    Dim r As Long, lo As ListObject
    Do While ThisWorkbook.Connections.Count > 0
        If ThisWorkbook.Connections(1).Name = "ThisWorkbookDataModel" Then Exit Do
        ThisWorkbook.Connections(1).Delete
    Loop
    Set Filled = Fresh
    Filled.Range("A1:C1").Value = Array("Region", "Units", "Price")
    For r = 0 To 5
        Filled.Cells(r + 2, 1).Value = Array("East", "West", "North")(r Mod 3)
        Filled.Cells(r + 2, 2).Value = r + 1
        Filled.Cells(r + 2, 3).Value = 1.5 * (r + 1)
    Next
    Filled.ListObjects.Add(xlSrcRange, Filled.Range("A1:C7"), , xlYes).Name = "Sales"
    Filled.Range("E1:F1").Value = Array("Name", "Head")
    Filled.Range("E2:F4").Value = [{"East","Ann";"West","Bob";"North","Cid"}]
    Filled.ListObjects.Add(xlSrcRange, Filled.Range("E1:F4"), , xlYes).Name = "Regions"
End Function

Private Sub Loaded(name As String)
    ThisWorkbook.Connections.Add2 "WorksheetConnection_" & name, "", "WORKSHEET;" & ThisWorkbook.FullName, ThisWorkbook.name & "!" & name, 7, True, False
End Sub

Function Model_Tables() As String
    Dim wb As Workbook, m As Model, c As WorkbookConnection, i As Long, k As Long
    On Error Resume Next
    Set wb = ThisWorkbook
    Filled
    Set m = wb.Model: Er
    Ps m.Name, m.ModelTables.Count, m.ModelRelationships.Count, m.ModelMeasures.Count: Er
    P m.DataModelConnection: Er
    Set c = wb.Connections.Add2("WorksheetConnection_Sales", "", "WORKSHEET;" & wb.FullName, wb.name & "!Sales", 7, True, False): Er
    Ps c.Name, c.Type, c.InModel, c.ModelTables.Count, c.ModelTables(1).Name, wb.Connections.Count: Er
    For i = 1 To wb.Connections.Count
        Ps wb.Connections(i).Name, wb.Connections(i).Type, wb.Connections(i).InModel, wb.Connections(i).Description
    Next
    Loaded "Regions": Er
    P m.ModelTables.Count: Er
    For i = 1 To m.ModelTables.Count
        Q m.ModelTables(i), "Name", "SourceName", "RecordCount", "SourceWorkbookConnection", "ModelTableColumns", "_Default", "Parent"
        For k = 1 To m.ModelTables(i).ModelTableColumns.Count
            Ps m.ModelTables(i).ModelTableColumns(k).Name, m.ModelTables(i).ModelTableColumns(k).DataType
        Next
    Next
    P m.ModelTables("Sales").Name: Er: P m.ModelTables("none").Name: Er: P m.ModelTables(9).Name: Er: P m.ModelTables("Sales").ModelTableColumns("Units").Name: Er
    P m.DataModelConnection.Name: Er: P m.DataModelConnection.Type: Er: P m.DataModelConnection.ModelConnection.CommandText: Er: P m.DataModelConnection.ModelConnection.CommandType: Er
    P c.WorksheetDataConnection.CommandText: Er: P c.WorksheetDataConnection.CommandType: Er: T Replace(c.WorksheetDataConnection.Connection, wb.FullName, "book"): Er
    Range("B2").Value = 100: c.Refresh: Er: P m.ModelTables("Sales").RecordCount: Er
    wb.Worksheets("Data").ListObjects("Sales").ListRows.Add.Range.Value = Array("West", 7, 1): m.Refresh: Er: P m.ModelTables("Sales").RecordCount: Er
    m.ModelTables("Regions").Refresh: Er
    m.Initialize: Er
    c.Delete: Er: Ps m.ModelTables.Count, wb.Connections.Count
    Model_Tables = Done
End Function

Function Model_Relations() As String
    Dim wb As Workbook, m As Model, r As ModelRelationship, a As ModelTable, b As ModelTable
    On Error Resume Next
    Set wb = ThisWorkbook
    Filled: Loaded "Sales": Loaded "Regions": Er
    Set m = wb.Model: Set a = m.ModelTables("Sales"): Set b = m.ModelTables("Regions")
    Set r = m.ModelRelationships.Add(a.ModelTableColumns("Region"), b.ModelTableColumns("Name")): Er
    P m.ModelRelationships.Count: Er
    Q r, "Active", "ForeignKeyColumn", "ForeignKeyTable", "PrimaryKeyColumn", "PrimaryKeyTable", "Parent"
    Ps r.ForeignKeyColumn.Name, r.ForeignKeyTable.Name, r.PrimaryKeyColumn.Name, r.PrimaryKeyTable.Name: Er
    m.ModelRelationships.Add a.ModelTableColumns("Region"), b.ModelTableColumns("Name"): T "again": Er
    m.ModelRelationships.Add b.ModelTableColumns("Head"), a.ModelTableColumns("Region"): T "to many": Er
    r.Active = False: Er: P r.Active: Er: r.Active = True: Er: P r.Active: Er
    P m.ModelRelationships.Item(2).Active: Er
    r.Delete: Er: P m.ModelRelationships.Count: Er
    Model_Relations = Done
End Function

Function Model_Measures() As String
    Dim wb As Workbook, m As Model, x As ModelMeasure, a As ModelTable, f As Object
    On Error Resume Next
    Set wb = ThisWorkbook
    Filled: Loaded "Sales": Er
    Set m = wb.Model: Set a = m.ModelTables("Sales")
    Q m, "ModelFormatGeneral", "ModelFormatDate", "ModelFormatDecimalNumber", "ModelFormatWholeNumber", "ModelFormatPercentageNumber", "ModelFormatScientificNumber", "ModelFormatCurrency", "ModelFormatBoolean"
    Q m.ModelFormatDate, "FormatString": Q m.ModelFormatDecimalNumber, "UseThousandSeparator", "DecimalPlaces": Q m.ModelFormatWholeNumber, "UseThousandSeparator"
    Q m.ModelFormatPercentageNumber, "UseThousandSeparator", "DecimalPlaces": Q m.ModelFormatScientificNumber, "DecimalPlaces": Q m.ModelFormatCurrency, "Symbol", "DecimalPlaces"
    Set x = m.ModelMeasures.Add("Total", a, "SUM(Sales[Units])", m.ModelFormatWholeNumber(True), "all units"): Er
    Q x, "Name", "Formula", "Description", "AssociatedTable", "FormatInformation", "Parent"
    Ps x.AssociatedTable.Name, x.FormatInformation.UseThousandSeparator, m.ModelMeasures.Count: Er
    m.ModelMeasures.Add "Bad", a, "SUM(Sales[None])", m.ModelFormatGeneral: T "bad": Er: P m.ModelMeasures.Count
    m.ModelMeasures.Add "Total", a, "SUM(Sales[Price])", m.ModelFormatGeneral: T "again": Er: P m.ModelMeasures.Count
    m.ModelMeasures.Add "Mean", a, "AVERAGE(Sales[Price])", m.ModelFormatCurrency("$", 1): Er: Q m.ModelMeasures("Mean").FormatInformation, "Symbol", "DecimalPlaces"
    m.ModelMeasures.Add "Part", a, "=DIVIDE([Total],[Mean])", m.ModelFormatPercentageNumber(False, 3): Er: P m.ModelMeasures("Part").Formula: Er
    x.Formula = "SUM(Sales[Units])*2": Er: P x.Formula: Er
    x.Description = "twice": Er: P x.Description: Er
    x.FormatInformation = m.ModelFormatDecimalNumber(False, 1): Er: P x.FormatInformation: Er
    Set x.FormatInformation = m.ModelFormatDecimalNumber(False, 1): Er: P x.FormatInformation: Er
    x.Name = "Twice": Er: P x.Name: Er: P m.ModelMeasures("Part").Formula: Er
    P m.ModelMeasures("none").Name: Er: P m.ModelMeasures(9).Name: Er
    m.ModelMeasures("Mean").Delete: Er: P m.ModelMeasures.Count: Er
    Model_Measures = Done
End Function

Function Model_Pivot() As String
    Dim wb As Workbook, m As Model, pt As PivotTable, ws As Worksheet, i As Long, cf As CubeField
    On Error Resume Next
    Set wb = ThisWorkbook
    Set ws = Filled: Loaded "Sales": Loaded "Regions": Er
    Set m = wb.Model
    m.ModelRelationships.Add m.ModelTables("Sales").ModelTableColumns("Region"), m.ModelTables("Regions").ModelTableColumns("Name"): Er
    m.ModelMeasures.Add "Total", m.ModelTables("Sales"), "SUM(Sales[Units])", m.ModelFormatWholeNumber(True): Er
    Set pt = wb.PivotCaches.Create(xlExternal, wb.Connections("ThisWorkbookDataModel"), 8).CreatePivotTable("Data!R3C12", "Cube", , 8): Er
    Ps pt.Name, pt.PivotCache.SourceType, pt.PivotCache.OLAP, pt.PivotCache.WorkbookConnection.Name, pt.TableRange1, pt.CubeFields.Count, pt.PivotFields.Count: Er
    For i = 1 To pt.CubeFields.Count
        Set cf = pt.CubeFields(i)
        Ps cf.Name, cf.Caption, cf.Value, cf.CubeFieldType, cf.CubeFieldSubType, cf.Orientation, cf.PivotFields.Count, cf.IsDate, cf.ShowInFieldList
    Next
    pt.CubeFields("[Regions].[Head]").Orientation = xlRowField: Er: P pt.CubeFields("[Regions].[Head]").Position: Er
    P pt.AddDataField(pt.CubeFields("[Measures].[Total]"), "Units in all").Name: Er
    P pt.TableRange1: Er: Cells_ ws, "L3:N8"
    Set cf = pt.CubeFields.GetMeasure("[Sales].[Units]", xlSum, "Sum of units"): Er: Ps cf.Name, cf.Caption, cf.CubeFieldType, cf.Orientation: Er
    P pt.AddDataField(cf, "Again").Name: Er
    P pt.TableRange1: Er: Cells_ ws, "L3:N8"
    P pt.PivotFields.Count: Er
    For i = 1 To pt.PivotFields.Count
        Ps pt.PivotFields(i).Name, pt.PivotFields(i).Caption, pt.PivotFields(i).Orientation, pt.PivotFields(i).IsMemberProperty: Er
    Next
    pt.PivotFields("[Regions].[Head].[Head]").VisibleItemsList = Array("[Regions].[Head].&[Ann]", "[Regions].[Head].&[Cid]"): Er
    Cells_ ws, "L3:N8"
    P pt.PivotFields("[Regions].[Head].[Head]").VisibleItemsList: Er
    pt.CubeFields("[Regions].[Head]").ClearManualFilter: Er: Cells_ ws, "L3:N8"
    P pt.CubeFields("[Regions].[Head]").AllItemsVisible: Er
    T pt.MDX: Er
    pt.CubeFields("[Sales].[Region]").Orientation = xlPageField: Er: P pt.PageFields.Count: Er
    pt.CubeFields("[Sales].[Region]").CurrentPageName = "[Sales].[Region].&[East]": Er: P pt.CubeFields("[Sales].[Region]").CurrentPageName: Er: Cells_ ws, "L1:N8"
    pt.CubeFields("[Sales].[Region]").Orientation = xlHidden: Er
    P pt.CalculatedMembers.Count: Er
    pt.ConvertToFormulas False: Er: P ws.PivotTables.Count
    For i = 3 To 7
        Ps ws.Cells(i, 12).Formula, ws.Cells(i, 13).Formula
    Next
    Cells_ ws, "L3:N8"
    Model_Pivot = Done
End Function
