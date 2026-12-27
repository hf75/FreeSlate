' Where cells meet what lies over them: groups made from cells of a pivot table, notes as shapes, links of shapes, slicers of tables, maps and looks of the workbook.
Option Explicit

Private Sub Fill(ws As Worksheet)
    Dim r As Long
    ws.Range("A1:E1").Value = Array("Region", "Rep", "Amount", "Units", "Day")
    For r = 0 To 23
        ws.Cells(r + 2, 1).Value = Array("East", "West", "North", "South")(r Mod 4)
        ws.Cells(r + 2, 2).Value = Array("Ann", "Bob", "Cid")(r Mod 3)
        ws.Cells(r + 2, 3).Value = 100 + r * 10
        ws.Cells(r + 2, 4).Value = 1 + r Mod 5
        ws.Cells(r + 2, 5).Value = DateSerial(2024, 1 + r, 5)
    Next
End Sub

Private Function Table(field As String) As PivotTable
    Dim ws As Worksheet, pt As PivotTable
    Set ws = Fresh
    Fill ws
    Set pt = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="Data!R1C1:R25C5", Version:=8).CreatePivotTable(TableDestination:="Data!R3C9", TableName:="PT", DefaultVersion:=8)
    pt.PivotFields(field).Orientation = xlRowField
    pt.AddDataField pt.PivotFields("Units"), "Sum of Units", xlSum
    Set Table = pt
End Function

Private Sub Look(pt As PivotTable)
    Dim r As Long, k As Long, s As String, f As Object
    For Each f In pt.PivotFields
        s = s & f.Name & ";"
    Next
    T s
    s = ""
    For Each f In pt.RowFields
        s = s & f.Name & " " & f.PivotItems.Count & ";"
    Next
    T s
    s = pt.TableRange1.Address(0, 0)
    For r = 1 To pt.TableRange1.Rows.Count
        If r > 12 Then Exit For
        For k = 1 To pt.TableRange1.Columns.Count
            s = s & "|" & pt.TableRange1.Cells(r, k).Text
        Next
    Next
    T s
End Sub

Function By_Dates() As String
    Dim pt As PivotTable, c As Range
    On Error Resume Next
    Set pt = Table("Day")
    pt.PivotFields("Day").Ungroup: Err.Clear
    Set c = pt.RowRange.Cells(2, 1)
    P c.Ungroup: Er
    Look pt
    P c.Group: Er
    Look pt
    P pt.RowRange.Cells(2, 1).Ungroup: Er
    Look pt
    P c.Group(True, True, 7, Array(False, False, False, True, False, False, False)): Er
    Look pt
    P c.Ungroup: Er
    P c.Group(Start:=True, End:=True, Periods:=Array(False, False, False, False, True, False, True)): Er
    Look pt
    P pt.RowRange.Cells(2, 1).ShowDetail: Er
    pt.RowRange.Cells(2, 1).ShowDetail = False: Er
    Look pt
    P pt.RowRange.Cells(2, 1).ShowDetail: Er
    pt.RowRange.Cells(2, 1).ShowDetail = True: Er
    P pt.RowRange.Cells(3, 1).ShowDetail: Er
    P pt.RowRange.Cells(2, 1).Ungroup: Er
    Look pt
    P c.Group(DateSerial(2024, 3, 1), DateSerial(2025, 3, 1), , Array(False, False, False, False, True, False, False)): Er
    Look pt
    P c.Ungroup: Er
    P c.Group(True, True, 1, Array(False, False, False, False, False, False, False)): Er
    P c.Group(True, True, 1, Array(False, False)): Er
    P c.Group(True, True, 1): Er
    Look pt
    By_Dates = Done
End Function

Function By_Steps() As String
    Dim pt As PivotTable, c As Range
    On Error Resume Next
    Set pt = Table("Amount")
    Set c = pt.RowRange.Cells(2, 1)
    P c.Ungroup: Er
    P c.Group: Er
    Look pt
    P c.Ungroup: Er
    P c.Group(100, 330, 50): Er
    Look pt
    P c.Group(150, 250, 25): Er
    Look pt
    P c.Ungroup: Er
    P c.Group(By:=100): Er
    Look pt
    P c.Ungroup: Er
    P c.Group(True, True, 0): Er
    P c.Group(300, 100, 10): Er
    P c.Group("x", True, 10): Er
    Look pt
    By_Steps = Done
End Function

Function By_Hand() As String
    Dim pt As PivotTable, ws As Worksheet, n As Long
    On Error Resume Next
    Set pt = Table("Region")
    Set ws = pt.Parent
    Look pt
    P ws.Range("I4").Group: Er
    P ws.Range("I4:I5").Group: Er
    Look pt
    Ps ws.Range("I4").Value, ws.Range("I4").PivotItem.ShowDetail, ws.Range("I5").PivotItem.ShowDetail
    P ws.Range("I4").Ungroup: Er
    Look pt
    P Union(ws.Range("I4"), ws.Range("I6")).Group: Er
    Look pt
    P ws.Range("I5").Ungroup: Er
    Look pt
    P ws.Range("I4").Ungroup: Er
    Look pt
    P ws.Range("I3").Group: Er
    P ws.Range("J4").Group: Er
    P ws.Range("J4:J5").Group: Er
    P ws.Range("I4:J5").Group: Er
    Look pt
    P ws.Range("I8").Group: Er
    P ws.Rows("4:5").Group: Er
    P ws.Rows(4).OutlineLevel: Er
    P ws.Range("I4").ShowDetail: Er
    ws.Range("I4").ShowDetail = False: Er
    P ws.Range("J4").ShowDetail: Er
    n = ThisWorkbook.Sheets.Count
    ws.Range("J4").ShowDetail = True: Er
    Ps ThisWorkbook.Sheets.Count - n, ActiveSheet.ListObjects.Count, ActiveSheet.ListObjects(1).Range, ActiveSheet.Index - ws.Index
    ws.Range("J4").ShowDetail = False: Er
    P ws.Range("I3").ShowDetail: Er
    P ThisWorkbook.Sheets.Count - n
    By_Hand = Done
End Function

Function Notes_As_Shapes() As String
    Dim ws As Worksheet, s As Shape, c As Comment
    On Error Resume Next
    Set ws = Fresh
    ws.Range("B3").AddComment "first": ws.Range("D9").AddComment "second"
    ws.Shapes.AddShape 1, 300, 10, 50, 20
    Ps ws.Shapes.Count, ws.Comments.Count, ws.DrawingObjects.Count
    For Each s In ws.Shapes
        Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "Visible", "Placement", "Locked", "TopLeftCell", "BottomRightCell", "ZOrderPosition", "Rotation", "HasChart", "Connector", "Child", "AlternativeText", "Title", "OnAction", "LockAspectRatio"
    Next
    Set c = ws.Range("B3").Comment
    Set s = c.Shape
    Ps TypeName(s), TypeName(s.Parent), TypeName(s.TextFrame), TypeName(s.TextFrame2), TypeName(s.Fill), TypeName(s.Line), TypeName(s.OLEFormat), TypeName(s.DrawingObject): Er
    P TypeName(s.TopLeftCell): Er: P TypeName(s.Hyperlink): Er: P TypeName(s.ControlFormat): Er: P s.Script Is Nothing: Er
    Q s.TextFrame, "AutoSize", "HorizontalAlignment", "VerticalAlignment", "Orientation", "ReadingOrder", "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "AutoMargins", "HorizontalOverflow", "VerticalOverflow"
    Q s.Fill, "Visible", "Type", "Transparency": Q s.Fill.ForeColor, "RGB", "SchemeColor", "Type", "ObjectThemeColor": Q s.Fill.BackColor, "RGB", "Type"
    Q s.Line, "Visible", "Weight", "DashStyle", "Style", "Transparency": Q s.Line.ForeColor, "RGB", "SchemeColor", "Type"
    Q s.Shadow, "Visible", "OffsetX", "OffsetY", "Transparency", "Obscured": Q s.Shadow.ForeColor, "RGB"
    s.Width = 200: Note: s.Height = 80: Note: Ps s.Left, s.Top, s.Width, s.Height
    s.Left = 150: Note: s.Top = 60: Note: Ps s.Left, s.Top, s.Width, s.Height
    s.ScaleWidth 0.5, msoFalse: Note: s.ScaleHeight 2, msoFalse: Note: Ps s.Left, s.Top, s.Width, s.Height
    s.ScaleWidth 1, msoTrue: Note: Ps s.Width, s.Height
    s.IncrementLeft 10: Note: s.IncrementTop -5: Note: Ps s.Left, s.Top
    s.Fill.ForeColor.RGB = RGB(200, 220, 240): Note: Ps s.Fill.ForeColor.RGB, s.Fill.Visible
    s.Fill.ForeColor.SchemeColor = 42: Note: Ps s.Fill.ForeColor.RGB, s.Fill.ForeColor.SchemeColor
    s.Line.ForeColor.RGB = RGB(255, 0, 0): Note: s.Line.Weight = 2: Note: Ps s.Line.ForeColor.RGB, s.Line.Weight
    s.Fill.Visible = msoFalse: Note: Ps s.Fill.Visible
    s.Line.Visible = msoFalse: Note: Ps s.Line.Visible
    s.Shadow.Visible = msoFalse: Note: Ps s.Shadow.Visible
    s.TextFrame.AutoSize = True: Note: Ps s.TextFrame.AutoSize, s.Width > 0, s.Height > 0
    s.TextFrame.AutoSize = False: Note: Ps s.TextFrame.AutoSize
    s.TextFrame.HorizontalAlignment = xlCenter: Note: s.TextFrame.VerticalAlignment = xlBottom: Note: Ps s.TextFrame.HorizontalAlignment, s.TextFrame.VerticalAlignment
    s.Placement = xlFreeFloating: Note: P s.Placement: Er: s.Placement = xlMove: Note: P s.Placement: Er
    P c.Visible: Er: s.Visible = msoTrue: Note: P c.Visible: Er: P s.Visible: Er: c.Visible = False: Note: P s.Visible: Er
    s.AutoShapeType = msoShapeRoundedRectangle: Note: P s.AutoShapeType: Er: P s.Type: Er
    s.Name = "Mine": Note: P s.Name: Er: P ws.Shapes("Mine").Type: Er: P c.Shape.Name: Er
    s.AlternativeText = "says": Note: P s.AlternativeText: Er
    P s.TextFrame.Characters.Text: Er: s.TextFrame.Characters.Text = "other": s.TextFrame.Characters.Font.Bold = False: Note: P c.Text: Er: s.TextFrame.Characters(2, 2).Font.Bold = True: Note: P s.TextFrame.Characters(2, 1).Font.Bold: Er: P s.TextFrame.Characters(4, 1).Font.Bold: Er
    P s.TextFrame.Characters.Count: Er: s.TextFrame.Characters.Font.Size = 12: Note: P s.TextFrame.Characters.Font.Size: Er: P s.TextFrame2.TextRange.Text: Er
    P c.Shape Is s: Er: P s.ID > 0: Er
    s.Delete: Note: Ps ws.Comments.Count, ws.Shapes.Count, ws.Range("B3").Comment Is Nothing
    P s.Name: Er
    P ws.Shapes(1).Name: Er
    ws.Range("D9").Comment.Delete: Note: P ws.Shapes.Count
    Notes_As_Shapes = Done
End Function

Function Links_Of_Shapes() As String
    Dim ws As Worksheet, h As Hyperlink, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(1, 200, 10, 50, 20)
    Set h = ws.Hyperlinks.Add(s, "https://example.com/a", "", "tip"): Er
    Q h, "Type", "Name", "Address", "SubAddress", "ScreenTip", "TextToDisplay", "EmailSubject"
    Ps TypeName(h.Shape), TypeName(h.Parent), h.Shape.Name: Er
    P TypeName(h.Range): Er
    ws.Hyperlinks.Add ws.Range("A1"), "https://example.com/b": Er
    ws.Hyperlinks.Add ws.Shapes.AddShape(9, 300, 10, 50, 20), "", "Data!C7": Er
    ws.Hyperlinks.Add ws.Range("B2"), "", "Data!C8", , "there": Er
    P ws.Hyperlinks.Count: Er
    For Each h In ws.Hyperlinks
        Ps h.Type, h.Name, h.Address, h.SubAddress
    Next
    Ps ws.Shapes(2).Hyperlink.SubAddress, ws.Range("A1:C3").Hyperlinks.Count, ws.Cells.Hyperlinks.Count
    ws.Shapes(1).Hyperlink.Delete: Er
    P ws.Hyperlinks.Count: Er
    P ws.Shapes(1).Hyperlink.Address: Er
    ws.Hyperlinks.Delete: Er
    P ws.Hyperlinks.Count: Er
    Links_Of_Shapes = Done
End Function

Function Slicers_Of_Tables() As String
    Dim ws As Worksheet, lo As ListObject, s As Slicer
    On Error Resume Next
    Set ws = Fresh
    Fill ws
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:E25"), , xlYes): lo.Name = "Sales"
    P lo.Slicers.Count: Er
    Set s = ThisWorkbook.SlicerCaches.Add2(lo, "Region").Slicers.Add(ws, , "Region", "Where", 10, 400, 144, 194.25): Er
    P lo.Slicers.Count: Er: P lo.Slicers(1).Name: Er: P lo.Slicers("Region").Caption: Er: P lo.Slicers(2).Name: Er: P lo.Slicers("none").Name: Er: P TypeName(lo.Slicers): Er: P TypeName(lo.Slicers.Parent): Er
    Ps s.SlicerCache.List, s.SlicerCache.ListObject.Name, TypeName(s.SlicerCache.PivotTables), s.SlicerCache.SlicerItems.Count: Er
    P s.SlicerCache.PivotTables.Count: Er
    s.SlicerCache.SlicerItems("East").Selected = False: Er
    P ws.Range("A1:A25").SpecialCells(xlCellTypeVisible).Count: Er: P ws.FilterMode: Er
    s.SlicerCache.ClearManualFilter: Er
    P ws.Range("A1:A25").SpecialCells(xlCellTypeVisible).Count: Er
    P ws.Range("A1").QueryTable.Name: Er: P lo.QueryTable.Name: Er
    s.Delete: Er: P lo.Slicers.Count: Er: P ThisWorkbook.SlicerCaches.Count: Er
    Slicers_Of_Tables = Done
End Function

Function Looks_Of_The_Workbook() As String
    Dim wb As Workbook, ws As Worksheet, i As Long
    On Error Resume Next
    Set wb = ThisWorkbook
    Set ws = Fresh
    P wb.DefaultSlicerStyle: Er: P wb.DefaultTimelineStyle: Er
    wb.DefaultSlicerStyle = "SlicerStyleDark2": Note: P wb.DefaultSlicerStyle: Er
    wb.DefaultSlicerStyle = "none": Note: P wb.DefaultSlicerStyle: Er
    wb.DefaultTimelineStyle = "TimeSlicerStyleDark3": Note: P wb.DefaultTimelineStyle: Er
    P TypeName(wb.TableStyles("SlicerStyleLight1")): Er: P TypeName(wb.TableStyles("TimeSlicerStyleLight1")): Er: P wb.TableStyles("SlicerStyleLight1").ShowAsAvailableSlicerStyle: Er: P wb.TableStyles("SlicerStyleLight1").ShowAsAvailableTableStyle: Er
    ws.Range("A1").NumberFormat = "0.0000""x""": Note
    wb.DeleteNumberFormat "0.0000""x""": Note: P ws.Range("A1").NumberFormat: Er
    wb.DeleteNumberFormat "0.0000""x""": Note
    wb.DeleteNumberFormat "0.00": Note
    P TypeName(wb.Theme): Er
    For i = 1 To 12
        Ps i, wb.Theme.ThemeColorScheme.Colors(i).RGB, wb.Theme.ThemeColorScheme.Colors(i).ThemeColorSchemeIndex
    Next
    P wb.Theme.ThemeColorScheme.Colors(13).RGB: Er
    Ps wb.Theme.ThemeFontScheme.MajorFont(1).Name, wb.Theme.ThemeFontScheme.MinorFont(1).Name: Er
    wb.Theme.ThemeColorScheme.Colors(5).RGB = RGB(1, 2, 3): Note
    ws.Range("A1").Interior.ThemeColor = xlThemeColorAccent1: Note
    Ps wb.Theme.ThemeColorScheme.Colors(5).RGB, ws.Range("A1").Interior.Color
    P ws.DisplayPageBreaks: Er: ws.DisplayPageBreaks = True: Note: P ws.DisplayPageBreaks: Er: ws.DisplayPageBreaks = False: Note: P ws.DisplayPageBreaks: Er
    P ws.CircularReference Is Nothing: Er
    ws.Range("C3").Formula = "=D3": ws.Range("D3").Formula = "=C3+1": Note
    P ws.CircularReference: Er
    ws.Range("D3").ClearContents: Note: P ws.CircularReference Is Nothing: Er
    Looks_Of_The_Workbook = Done
End Function

Function Maps() As String
    Dim wb As Workbook, ws As Worksheet, m As XmlMap, s As String, x As String, r As Long
    On Error Resume Next
    Set wb = ThisWorkbook
    Set ws = Fresh
    s = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema""><xs:element name=""list""><xs:complexType><xs:sequence>" & _
        "<xs:element name=""title"" type=""xs:string""/><xs:element name=""row"" maxOccurs=""unbounded""><xs:complexType><xs:sequence>" & _
        "<xs:element name=""name"" type=""xs:string""/><xs:element name=""value"" type=""xs:double""/></xs:sequence></xs:complexType></xs:element>" & _
        "</xs:sequence></xs:complexType></xs:element></xs:schema>"
    P wb.XmlMaps.Count: Er
    Set m = wb.XmlMaps.Add(s, "list"): Er
    P wb.XmlMaps.Count: Er
    Q m, "Name", "RootElementName", "IsExportable", "ShowImportExportValidationErrors", "SaveDataSourceDefinition", "AdjustColumnWidth", "PreserveColumnFilter", "PreserveNumberFormatting", "AppendOnImport", "Schemas", "RootElementNamespace", "DataBinding", "WorkbookConnection"
    P m.Schemas.Count: Er: P m.Schemas(1).Name: Er: P Len(m.Schemas(1).XML) > 0: Er: P TypeName(m.Schemas(1).Namespace): Er
    ws.Range("A1").XPath.SetValue m, "/list/title": Er
    P ws.Range("A1").XPath.Value: Er: P ws.Range("A1").XPath.Map.Name: Er: P ws.Range("A1").XPath.Repeating: Er: P ws.Range("B1").XPath.Value: Er
    ws.Range("A3").Value = "name": ws.Range("B3").Value = "value"
    ws.Range("A3").XPath.SetValue m, "/list/row/name", , True: Er
    ws.Range("B3").XPath.SetValue m, "/list/row/value", , True: Er
    P ws.ListObjects.Count: Er: P ws.ListObjects(1).Range: Er: P ws.ListObjects(1).SourceType: Er: P ws.ListObjects(1).XmlMap.Name: Er: P ws.ListObjects(1).ListColumns(1).XPath.Value: Er: P ws.ListObjects(1).ListColumns.Count: Er
    P m.IsExportable: Er
    x = "<list><title>Top</title><row><name>a</name><value>1.5</value></row><row><name>b</name><value>2</value></row></list>"
    P m.ImportXml(x): Er
    P ws.Range("A1").Value: Er: P ws.ListObjects(1).Range: Er
    For r = 3 To 6
        Ps ws.Cells(r, 1).Value, ws.Cells(r, 2).Value
    Next
    x = "": P m.ExportXml(x): Er: T Replace(Replace(x, vbCr, ""), vbLf, "")
    P m.ImportXml("<list><title>Other</title></list>", True): Er: P ws.Range("A1").Value: Er: P ws.ListObjects(1).Range: Er
    P m.ImportXml("<list><title>Again</title><row><name>c</name><value>x</value></row></list>", True): Er: Ps ws.Range("A1").Value, ws.Range("A4").Value, ws.Range("B4").Value
    P m.ImportXml("<list><title>", True): Er
    P TypeName(ws.XmlMapQuery("/list/title")): Er: P ws.XmlMapQuery("/list/title"): Er: P ws.XmlDataQuery("/list/row/name"): Er: P ws.XmlMapQuery("/list/none") Is Nothing: Er
    ws.Range("A1").XPath.Clear: Er: P ws.Range("A1").XPath.Value: Er
    m.Name = "Mine": Er: P m.Name: Er
    P wb.XmlMaps("Mine").Name: Er: P wb.XmlMaps(2).Name: Er
    m.AppendOnImport = True: Er: P m.AppendOnImport: Er
    m.Delete: Er: P wb.XmlMaps.Count: Er: P ws.ListObjects.Count: Er: P ws.ListObjects(1).SourceType: Er
    P m.Name: Er
    Maps = Done
End Function

Function Steps_Of_Itself() As String
    Dim pt As PivotTable, v As Variant, ws As Worksheet
    On Error Resume Next
    For Each v In Array(0.5, 1, 4, 9, 10, 11, 47, 99, 100, 101, 230, 999, 1000, 1001, 5000, 10000, 12345, 99999, 100000, 1000000)
        Set ws = Fresh
        ws.Range("A1:B1").Value = Array("N", "U"): ws.Range("A2").Value = 3: ws.Range("A3").Value = 3 + v: ws.Range("A4").Value = 3 + v / 2: ws.Range("B2:B4").Value = 1
        Set pt = ThisWorkbook.PivotCaches.Create(xlDatabase, "Data!R1C1:R4C2", 8).CreatePivotTable("Data!R3C9", "PT", , 8)
        pt.PivotFields("N").Orientation = xlRowField
        pt.AddDataField pt.PivotFields("U"), "S", xlSum
        pt.RowRange.Cells(2, 1).Group: Er
        Ps v, pt.PivotFields("N").PivotItems.Count, pt.RowRange.Cells(2, 1).Text
    Next
    Steps_Of_Itself = Done
End Function

Function Formats_And_Kinds() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    ThisWorkbook.DeleteNumberFormat "0.00": T "a": Er
    ThisWorkbook.DeleteNumberFormat "0.0000""y""": T "b": Er
    Set s = ws.Range("B3").AddComment("first").Shape
    P TypeName(s): Er: P TypeName(s.Parent): Er: P TypeName(s.TextFrame): Er: P TypeName(s.Fill): Er: P TypeName(s.Line): Er: P TypeName(s.OLEFormat): Er
    s.OnAction = "x": Er: s.LockAspectRatio = msoTrue: Er: P s.LockAspectRatio: Er: s.Locked = False: Er: P s.Locked: Er
    s.Fill.Transparency = 0.5: Er: P s.Fill.Transparency: Er: s.Line.DashStyle = msoLineDash: Er: P s.Line.DashStyle: Er
    s.TextFrame.MarginLeft = 3: Er: P s.TextFrame.MarginLeft: Er: P s.TextFrame.AutoMargins: Er
    s.Shadow.Visible = msoTrue: Er: P s.Shadow.Visible: Er
    P ws.Range("B3").Comment.Shape.TopLeftCell: Er: P s.BottomRightCell: Er
    s.Left = 0: Er: s.Top = 0: Er: s.Width = 1: Er: Ps s.Left, s.Top, s.Width
    s.Left = -5: Er: P s.Left: Er
    Formats_And_Kinds = Done
End Function
