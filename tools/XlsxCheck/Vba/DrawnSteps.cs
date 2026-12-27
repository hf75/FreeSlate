using System.Globalization;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Macros as the recorder and people write them that make shapes, controls, charts, pivot tables and slicers: what the objects tell the macro, what stands in the workbook after it, what a file keeps, and
/// that one undo takes a run back. What Excel answers is asked by questions/vba/vbaexcel3; here the ways through it are walked without Excel.
/// </summary>
public sealed partial class DrawnSteps : SmallSteps
{
    public override string Name => "drawn by macros";

    const string Data = """
        Sub Fill()
            Dim i As Long
            ActiveSheet.Range("A1").Value = "Region": ActiveSheet.Range("B1").Value = "Product": ActiveSheet.Range("C1").Value = "Units": ActiveSheet.Range("D1").Value = "Amount"
            For i = 2 To 13
                ActiveSheet.Cells(i, 1).Value = Array("North", "South", "West")(i Mod 3)
                ActiveSheet.Cells(i, 2).Value = Array("Nuts", "Bolts")(i Mod 2)
                ActiveSheet.Cells(i, 3).Value = i
                ActiveSheet.Cells(i, 4).Value = i * 10
            Next
        End Sub
        Function Told(ParamArray parts()) As String
            Dim i As Long
            For i = 0 To UBound(parts)
                Told = Told & IIf(i > 0, "|", "") & parts(i)
            Next
        End Function

        """;

    public override void Run(string folder)
    {
        foreach (var steps in new Action[] { Shapes, Texts, Groups, () => Controls(), Charts, Pivots, Slicers, () => Queries(), () => Joined(), () => Modelled(), () => Cubed(), Errors })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    partial void Controls();

    partial void Queries();

    partial void Joined();

    partial void Modelled();

    partial void Cubed();

    /// <summary>Runs a macro named One in a workbook of its own; its answer, or its error.</summary>
    static (string Told, MacroWorkbook At) Ran(string body, string more = "")
    {
        var at = new MacroWorkbook([("Module1", Data + "Function One() As String\r\n" + body + "\r\nEnd Function\r\n" + more)], new DateTime(2026, 1, 15, 9, 0, 0));
        at.Book.History.Begin("a macro");
        try
        {
            return (at.Run("One"), at);
        }
        catch (VbaException e)
        {
            return ($"error {e.Number}: {e.Message}", at);
        }
    }

    static Worksheet First(Workbook book) => book.Sheets[0];

    /// <summary>The first sheet of the workbook as its file has it, read in the same language, which the usual width of columns is of.</summary>
    static Worksheet Saved(Workbook book)
    {
        var again = Workbook.Open(book.ToArray());
        again.Culture = book.Culture;
        return First(again);
    }

    static string Rounded(double number) => Math.Round(number, 2).ToString(CultureInfo.InvariantCulture);

    static string Places(Worksheet sheet) => string.Join(" ", sheet.Drawings.Select(d => $"{d.Kind}:{Rounded(d.Left)},{Rounded(d.Top)},{Rounded(d.Width)},{Rounded(d.Height)}"));

    void Shapes()
    {
        var (told, at) = Ran("""
                ActiveSheet.Shapes.AddShape(msoShapeRoundedRectangle, 84.75, 54, 180, 45).Select
                Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = "Start"
                With Selection.ShapeRange.Fill
                    .Visible = msoTrue
                    .ForeColor.RGB = RGB(255, 192, 0)
                    .Transparency = 0.25
                    .Solid
                End With
                With Selection.ShapeRange.Line
                    .Visible = msoTrue
                    .ForeColor.ObjectThemeColor = msoThemeColorAccent2
                    .Weight = 2.25
                End With
                Selection.Name = "Go"
                Selection.OnAction = "Act"
                Range("A1").Select
                With ActiveSheet.Shapes("Go")
                    .IncrementLeft 15.25
                    .Rotation = 30
                    One = Told(.Type, .AutoShapeType, .Left, .Top, .Width, .Height, .Fill.ForeColor.RGB, .Line.Weight, .TextFrame2.TextRange.Text, .OnAction, TypeName(Selection))
                End With
            """, "Sub Act()\r\nEnd Sub\r\n");
        Is("the recorder's shape", "1|5|100|54|180|45|49407|2,25|Start|Act|Range", told);
        Is("on its sheet", "Shape:100,54,180,45", Places(First(at.Book)));
        var kept = Saved(at.Book).Drawings[0];
        Is("in its file", ("Go", "Start", "Act", 30.0), (kept.Name, kept.Text, kept.Macro, kept.Rotation));
        at.Book.History.Undo();
        Is("a run is taken back at once", "", Places(First(at.Book)));
        at.Book.History.Redo();
        Is("and made again", "Shape:100,54,180,45", Places(First(at.Book)));

        (told, at) = Ran("""
                Dim s As Shape, a As Shape, b As Shape, n As Long
                Set a = ActiveSheet.Shapes.AddShape(msoShapeOval, 10, 10, 50, 50)
                Set b = ActiveSheet.Shapes.AddShape(msoShapeRectangle, 200, 100, 50, 50)
                With ActiveSheet.Shapes.AddConnector(msoConnectorStraight, 0, 0, 1, 1)
                    .ConnectorFormat.BeginConnect a, 1
                    .ConnectorFormat.EndConnect b, 1
                    .Line.EndArrowheadStyle = msoArrowheadTriangle
                    One = Told(.Connector, .ConnectorFormat.BeginConnectedShape.Name = a.Name, .Line.EndArrowheadStyle)
                End With
                ActiveSheet.Shapes.AddTextbox msoTextOrientationHorizontal, 300, 10, 80, 20
                ActiveSheet.Shapes.AddLine 10, 200, 110, 250
                With ActiveSheet.Shapes.BuildFreeform(msoEditingAuto, 10, 300)
                    .AddNodes msoSegmentLine, msoEditingAuto, 60, 350
                    .AddNodes msoSegmentLine, msoEditingAuto, 10, 350
                    .AddNodes msoSegmentLine, msoEditingAuto, 10, 300
                    .ConvertToShape.Name = "Corner"
                End With
                One = One & "|" & ActiveSheet.Shapes.Count & "|" & ActiveSheet.Shapes("Corner").Nodes.Count
                For n = ActiveSheet.Shapes.Count To 1 Step -1
                    Set s = ActiveSheet.Shapes(n)
                    If s.Type = msoAutoShape Or s.Type = msoTextBox Then s.Delete
                Next
                One = One & "|" & ActiveSheet.Shapes.Count
            """);
        Is("connectors, lines, outlines, deleted by kind", "-1|Wahr|2|6|3|2", told);
        // A connector is a shape to Type, too, and goes with them.
        Is("what is left in the file", "Connector Shape", string.Join(" ", Saved(at.Book).Drawings.Select(d => d.Kind)));

        // A picture as a fill: a dot of one color, whose file the macro writes itself.
        (told, at) = Ran("""
                Dim dot() As Byte, parts() As String, i As Long
                parts = Split("42 4D 3A 00 00 00 00 00 00 00 36 00 00 00 28 00 00 00 01 00 00 00 01 00 00 00 01 00 18 00 00 00 00 00 04 00 00 00 13 0B 00 00 13 0B 00 00 00 00 00 00 00 00 00 00 00 80 FF 00")
                ReDim dot(UBound(parts))
                For i = 0 To UBound(parts): dot(i) = CByte("&H" & parts(i)): Next
                Open "C:\dot.bmp" For Binary As #1: Put #1, , dot: Close #1
                With ActiveSheet.Shapes.AddShape(msoShapeRectangle, 10, 10, 50, 50)
                    .Fill.UserPicture "C:\dot.bmp"
                    One = Told(.Fill.Type)
                    .Fill.UserTextured "C:\dot.bmp"
                    One = One & "|" & Told(.Fill.Type, .Fill.TextureTile)
                    .Fill.Solid
                    One = One & "|" & .Fill.Type
                    .Fill.UserPicture "C:\dot.bmp"
                End With
                On Error Resume Next
                ActiveSheet.Shapes(1).Fill.UserPicture "C:\none.bmp"
                One = One & "|" & Err.Number
            """);
        Is("a picture as a fill", "6|4|-1|1|-2147024894", told);
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(at.Book.ToArray()));
        Is("the picture in the file", "image1.bmp 58", string.Join(" ", zip.Entries.Where(e => e.FullName.StartsWith("xl/media/", StringComparison.Ordinal)).Select(e => $"{e.Name} {e.Length}")));
    }

    void Texts()
    {
        var (told, at) = Ran("""
                With ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, 10, 10, 200, 60)
                    .TextFrame.Characters.Text = "One two three"
                    .TextFrame.Characters(5, 3).Font.Bold = True
                    .TextFrame.Characters(5, 3).Font.Color = RGB(255, 0, 0)
                    .TextFrame.HorizontalAlignment = xlHAlignCenter
                    With .TextFrame2
                        .VerticalAnchor = msoAnchorMiddle
                        .MarginLeft = 3
                        .TextRange.InsertAfter vbCr & "Next"
                        .TextRange.Paragraphs(2).ParagraphFormat.Bullet.Visible = msoTrue
                        One = Told(.TextRange.Runs.Count, .TextRange.Paragraphs.Count, .TextRange.Words(2).Text, .TextRange.Characters(5, 3).Font.Bold, .TextRange.Characters(1, 3).Font.Bold)
                    End With
                End With
            """);
        Is("letters, words, paragraphs", "3|2|two |-1|0", told);
        Is("the text in the file", "One two three\nNext", Saved(at.Book).Drawings[0].Text);
    }

    void Groups()
    {
        var (told, at) = Ran("""
                ActiveSheet.Shapes.AddShape(1, 10, 10, 30, 30).Name = "a"
                ActiveSheet.Shapes.AddShape(9, 60, 10, 30, 30).Name = "b"
                With ActiveSheet.Shapes.Range(Array("a", "b")).Group
                    .Name = "both"
                    .Left = 110
                    .GroupItems(2).Fill.ForeColor.RGB = vbRed
                    One = Told(.Type, .GroupItems.Count, .GroupItems("b").Left, .Width)
                End With
                ActiveSheet.Shapes("both").Duplicate.Left = 300
                One = One & "|" & ActiveSheet.Shapes.Count
                ActiveSheet.Shapes("both").Ungroup
                One = One & "|" & ActiveSheet.Shapes.Count & "|" & ActiveSheet.Shapes("a").Left
                ActiveSheet.Shapes.Range(Array("a", "b")).Align msoAlignLefts, msoFalse
                One = One & "|" & ActiveSheet.Shapes("b").Left
            """);
        Is("a group, a copy, taken apart, in line", "6|2|160|80|2|3|110|110", told);
        Is("the shapes in the file", "Group:300,22,80,30 Shape:110,10,30,30 Shape:110,10,30,30", string.Join(" ", Places(Saved(at.Book)).Split(' ').Order(StringComparer.Ordinal)));
    }

    void Charts()
    {
        var (told, at) = Ran("""
                Fill
                Range("C1:D13").Select
                ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select
                ActiveChart.SetSourceData Source:=Range("$C$1:$D$13")
                ActiveChart.ChartTitle.Text = "Sales"
                ActiveChart.SetElement msoElementLegendBottom
                ActiveChart.Axes(xlValue).MaximumScale = 150
                ActiveChart.Axes(xlCategory).HasTitle = True
                ActiveChart.Axes(xlCategory).AxisTitle.Text = "Order"
                ActiveChart.FullSeriesCollection(2).ChartType = xlLine
                ActiveChart.FullSeriesCollection(2).AxisGroup = 2
                ActiveChart.FullSeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(1, 2, 3)
                ActiveChart.SeriesCollection(1).HasDataLabels = True
                With ActiveChart.SeriesCollection(1)
                    One = Told(ActiveSheet.ChartObjects.Count, ActiveChart.SeriesCollection.Count, .Name, .Formula, .Format.Fill.ForeColor.RGB)
                End With
                ActiveChart.Parent.Name = "Chart of sales"
            """);
        Is("the recorder's chart", "1|2|Units|=SERIES(Sheet1!$C$1,,Sheet1!$C$2:$C$13,1)|197121", told);
        var chart = Saved(at.Book).Drawings[0];
        Is("its parts in the file", ("Chart of sales", "Sales", 2, 150.0), (chart.Name, chart.Chart!.Title, chart.Chart.Series.Count, chart.Chart.ValueAxis?.Maximum ?? 0));

        (told, at) = Ran("""
                Dim c As ChartObject
                Fill
                Set c = ActiveSheet.ChartObjects.Add(Left:=300, Top:=20, Width:=240, Height:=160)
                c.Chart.ChartType = xlPie
                With c.Chart.SeriesCollection.NewSeries
                    .Name = "Mine"
                    .Values = Range("D2:D4")
                    .XValues = Range("A2:A4")
                    .Points(2).Explosion = 20
                End With
                c.Chart.HasLegend = False
                One = Told(c.Chart.ChartType, c.Width, c.Chart.SeriesCollection(1).Points.Count, c.Chart.SeriesCollection(1).Name, c.Chart.HasLegend)
                c.Chart.Location xlLocationAsNewSheet, "Pie"
                One = One & "|" & ActiveSheet.Name & "|" & Charts.Count
            """);
        Is("a pie made by hand and moved to a sheet", "5|240|3|Mine|Falsch|Pie|1", told);
        Is("the sheets in the file", "Pie Sheet1", string.Join(" ", Workbook.Open(at.Book.ToArray()).Sheets.Select(s => s.Name).Order(StringComparer.Ordinal)));

        (told, at) = Ran("""
                Dim c As Chart, s As Shape
                Fill
                Set c = ActiveSheet.ChartObjects.Add(300, 20, 240, 160).Chart
                c.SetSourceData Range("D1:D4")
                Set s = c.Shapes.AddShape(msoShapeOval, 10, 10, 60, 40)
                s.TextFrame2.TextRange.Text = "Best"
                c.Shapes.AddTextbox msoTextOrientationHorizontal, 230, 150, 50, 20
                One = Told(c.Shapes.Count, s.Name, s.Left, c.Shapes(2).Left, c.Shapes(2).Top, ActiveSheet.Shapes.Count)
                c.Shapes.Range(Array(1, 2)).Group.Name = "Both"
                One = One & "|" & c.Shapes(1).GroupItems.Count
            """);
        // The places in a chart are told from 4 points inside it, and what goes beyond its edge is held at it.
        Is("shapes in a chart", "2|Oval 1|10|186|136|1|2", told);
        Is("a group of them in the file", "Both 14,14 226x146", string.Join(" ", Saved(at.Book).Charts.First().Shapes.Select(d => $"{d.Name} {Rounded(d.Left)},{Rounded(d.Top)} {Rounded(d.Width)}x{Rounded(d.Height)}")));

        (told, _) = Ran("""
                Dim c As Chart, l As DataLabel
                Fill
                Range("D1:D4").Select
                Set c = ActiveSheet.Shapes.AddChart2(-1, xlWaterfall, 300, 20, 240, 160).Chart
                c.SeriesCollection(1).HasDataLabels = True
                Set l = c.SeriesCollection(1).Points(2).DataLabel
                One = l.Text
                On Error Resume Next
                l.Text = "Mine": One = One & "|" & l.Text & "|" & Err.Number: Err.Clear
                l.Left = 20: One = One & "|" & Err.Number
            """);
        Is("labels of the newer kinds have no text and no place of their own", "30|30|445|445", told);
    }

    const string Table = """
            Dim pc As PivotCache, pt As PivotTable
            Fill
            Set pc = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="Sheet1!R1C1:R13C4")
            Set pt = pc.CreatePivotTable(TableDestination:="Sheet1!R3C7", TableName:="Sales")
            With pt.PivotFields("Region")
                .Orientation = xlRowField
                .Position = 1
            End With
            pt.AddDataField pt.PivotFields("Amount"), "Sum of amount", xlSum

        """;

    void Pivots()
    {
        var (told, at) = Ran(Table + """
                With pt.PivotFields("Product")
                    .Orientation = xlColumnField
                    .Position = 1
                End With
                One = Told(pt.TableRange1.Address, pt.RowRange.Address, pt.PivotFields("Region").PivotItems.Count, pt.GetPivotData("Sum of amount", "Region", "North").Value)
                pt.PivotFields("Region").PivotItems("West").Visible = False
                pt.PivotFields("Sum of amount").Function = xlCount
                pt.RowAxisLayout xlTabularRow
                One = One & "|" & Told(pt.TableRange1.Address, pt.PivotFields("Region").VisibleItems.Count, pt.DataFields(1).Function)
                ActiveSheet.Range("D2").Value = 1000
                pt.PivotCache.Refresh
                pt.PivotFields("Region").ClearAllFilters
                pt.DataFields(1).Function = xlSum
                One = One & "|" & pt.DataBodyRange.Cells(pt.DataBodyRange.Rows.Count, pt.DataBodyRange.Columns.Count).Value
            """);
        Is("the recorder's pivot table", "$G$3:$J$8|$G$4:$G$8|3|300|$G$3:$J$7|2|-4112|1880", told);
        var table = Saved(at.Book).PivotTables[0];
        Is("in its file", ("Sales", 1, 1, 1), (table.Name, table.RowFields.Count, table.ColumnFields.Count, table.DataFields.Count));
    }

    void Slicers()
    {
        var (told, at) = Ran(Table + """
                Dim sc As SlicerCache, s As Slicer
                Set sc = ActiveWorkbook.SlicerCaches.Add2(pt, "Region")
                Set s = sc.Slicers.Add(ActiveSheet, , "Regions", "Region", 10, 400, 144, 120)
                sc.SlicerItems("West").Selected = False
                One = Told(s.Name, s.Caption, sc.SlicerItems.Count, sc.VisibleSlicerItems.Count, pt.PivotFields("Region").PivotItems("West").Visible, sc.PivotTables.Count)
                sc.ClearManualFilter
                One = One & "|" & sc.VisibleSlicerItems.Count
            """);
        Is("a slicer that chooses", "Regions|Region|3|2|Falsch|1|3", told);
        Is("a slicer in the file", 1, Saved(at.Book).Slicers.Count);
    }

    void Errors()
    {
        string Told(string line) => Ran("    On Error Resume Next\r\n    " + line + "\r\n    One = Err.Number").Told;
        Is("a shape that is not there", "-2147024809", Told("ActiveSheet.Shapes(\"no\").Delete"));
        Is("a chart that is not there", "1004", Told("ActiveSheet.ChartObjects(1).Delete"));
        Is("no chart in front", "91", Told("ActiveChart.HasTitle = True"));
        Is("a table that is not there", "1004", Told("ActiveSheet.PivotTables(\"no\").RefreshTable"));
        Is("what a shape is not", "438", Told("ActiveSheet.Shapes.AddShape(1, 1, 1, 9, 9).ControlFormat.Value = 1"));
        Is("a kind of shape there is not", "1004", Told("ActiveSheet.Shapes.AddShape 0, 1, 1, 9, 9"));
    }
}
