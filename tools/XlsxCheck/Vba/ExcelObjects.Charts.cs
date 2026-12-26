using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Vba;

namespace XlsxCheck.Vba;

// What a program tells of its user's doings with a chart, and what macros hear of it.
public sealed partial class ExcelObjects
{
    const string Hearing = """
        Private WithEvents shown As Chart
        Public Sub Hear()
            Set shown = Worksheets(1).ChartObjects(1).Chart
        End Sub
        Public Function Picked() As String
            Picked = TypeName(Selection)
        End Function
        Private Sub shown_Activate()
            Debug.Print "in"
        End Sub
        Private Sub shown_Deactivate()
            Debug.Print "out"
        End Sub
        Private Sub shown_Select(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long)
            Debug.Print "select " & ElementID & " " & Arg1 & " " & Arg2
        End Sub
        Private Sub shown_MouseDown(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
            Debug.Print "down " & Button & " " & Shift & " " & x & " " & y
        End Sub
        Private Sub shown_MouseMove(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
            Debug.Print "move " & x & " " & y
        End Sub
        Private Sub shown_BeforeDoubleClick(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long, Cancel As Boolean)
            Debug.Print "twice " & ElementID
            Cancel = ElementID = 4
        End Sub
        Private Sub shown_BeforeRightClick(Cancel As Boolean)
            Cancel = True
        End Sub
        Private Sub shown_SeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
            Debug.Print "pulled " & SeriesIndex & " " & PointIndex
        End Sub
        Private Sub shown_Resize()
            Debug.Print "size"
        End Sub
        Private Sub shown_Calculate()
            Debug.Print "drawn"
        End Sub
        """;

    void InCharts()
    {
        var host = new Host { Allows = true };
        var excel = new ExcelApplication(host);
        var book = Book(Hearing, "", "Public Sub Listen()\n    ThisWorkbook.Hear\nEnd Sub\nPublic Function Picked() As String\n    Picked = ThisWorkbook.Picked\nEnd Function\n");
        var sheet = book.Sheets[0];
        foreach (var (row, name, value) in new[] { (1, "a", 3), (2, "b", 5), (3, "c", 4) })
            (sheet[row, 0], sheet[row, 1]) = (name, value);
        sheet[0, 1] = "Sold";
        sheet.SetFormula(5, 3, "B2*2");
        var chart = sheet.AddChart(ChartKind.Column, "A1:B4", 150, 10, 300, 200);
        chart.Title = "Sold";
        excel.Open(book);
        excel.EnableMacros(book);
        Wait(excel.RunAsync("Listen"));

        var column = chart.Layout.Find(ChartPartKind.Series, 0, 1);
        Wait(excel.SelectAsync(chart, column));
        Is("a click into a column selects the series", "in;select 3 1 -1;", host.Said());
        Is("which macros see", "Series", Wait(excel.RunAsync("Picked")).ToText());
        Wait(excel.SelectAsync(chart, column, true));
        Is("a second one the point", "select 3 1 2;", host.Said());
        Wait(excel.SelectAsync(chart, column, true));
        Is("the same again nothing", "", host.Said());
        Wait(excel.SelectAsync(chart, chart.Layout.Find(ChartPartKind.Title)));
        Is("the title", "select 4 0 0;", host.Said());
        Wait(excel.MouseAsync(chart, ChartMouse.Down, 1, 2, 30, 40));
        Wait(excel.MouseAsync(chart, ChartMouse.Move, 0, 0, 31, 41));
        Is("the mouse", "down 1 2 30 40;move 31 41;", host.Said());
        var title = chart.Layout.Find(ChartPartKind.Title)!;
        Is("a macro takes the double click on the title", true, Wait(excel.DoubleClickAsync(chart, (int)((title.Left + title.Width / 2) * 96 / 72), (int)((title.Top + title.Height / 2) * 96 / 72))));
        Is("and leaves the one beside it", false, Wait(excel.DoubleClickAsync(chart, 10, 100)));
        Is("told of both", "twice 4;twice 2;", host.Said());
        Is("the right button is refused", true, Wait(excel.RightClickAsync(chart)));
        Wait(excel.ResizedAsync(chart));
        Wait(excel.PointChangedAsync(chart, 1, 3));
        Is("another size, a point pulled", "size;pulled 1 3;", host.Said());
        Wait(excel.EnterAsync(sheet, new CellRef(1, 1), "9"));
        Is("another value it shows", "drawn;", host.Said());
        Wait(excel.EnterAsync(sheet, new CellRef(8, 1), "9"));
        Is("one it does not show", "", host.Said());
        Wait(excel.SelectAsync(sheet, new RangeRef(new CellRef(0, 0))));
        Is("cells selected again", "out;", host.Said());
    }

    void Publishing()
    {
        var book = Workbook.Create("Plan");
        var sheet = book.Sheets[0];
        (sheet[0, 0], sheet[0, 1], sheet[1, 0]) = ("Umsätze & mehr", 5, "low");
        sheet.SetFormula(1, 1, "B1*3");
        book.Calculate();
        var part = sheet.Publish(PublishedKind.Range, "plan.htm", "A1:B2", "figures", "Q1 < Q2");
        var page = part.ToHtml();
        Is("a page of a range", "1 1 1", $"{Times(page, "id=\"figures\"")} {Times(page, "<table")} {Times(page, "<h1")}");
        Is("with its title and its texts", true, page.Contains("Q1 &lt; Q2", StringComparison.Ordinal) && page.Contains("mehr", StringComparison.Ordinal) && page.Contains(">15<", StringComparison.Ordinal));
        page = page.Replace("</body>", "<p>mine</p></body>", StringComparison.Ordinal);
        sheet[0, 1] = 7;
        book.Calculate();
        page = part.ToHtml(page);
        Is("published anew it takes its own place", "1 1 mine", $"{Times(page, "id=\"figures\"")} {Times(page, "<table")} {(page.Contains("<p>mine</p>", StringComparison.Ordinal) ? "mine" : "")}");
        Is("with what is there now", true, page.Contains(">21<", StringComparison.Ordinal) && !page.Contains(">15<", StringComparison.Ordinal));
        sheet.AddChart(ChartKind.Column, "A1:B2", 150, 10, 200, 150).Title = "Heights";
        var whole = sheet.Publish(PublishedKind.Sheet, "plan.htm", id: "all");
        page = whole.ToHtml(page);
        Is("another part stands behind it", true, page.IndexOf("id=\"all\"", StringComparison.Ordinal) > page.IndexOf("id=\"figures\"", StringComparison.Ordinal));
        Is("a chart lies over the cells", true, page.Contains("Heights", StringComparison.Ordinal) && page.Contains("<svg", StringComparison.Ordinal));
        Is("the sheet first", "all, figures", string.Join(", ", book.PublishedParts.Select(p => p.Id)));
        sheet.Publish(PublishedKind.PrintArea, "other.htm", id: "ALL");
        Is("a name is given once", "ALL, figures", string.Join(", ", book.PublishedParts.Select(p => p.Id)));
        Refused<InvalidOperationException>("no filter to publish", () => sheet.Publish(PublishedKind.AutoFilter, "f.htm").ToHtml());
        Refused<InvalidOperationException>("a chart that is no sheet", () => sheet.Publish(PublishedKind.Chart, "f.htm"));
        Refused<ArgumentException>("no range", () => sheet.Publish(PublishedKind.Range, "f.htm", "nonsense"));
        using var again = Workbook.Open(book.ToArray());
        Is("kept in the file", "plan.htm $A$1:$B$2 Q1 < Q2", again.PublishedParts.Where(p => p.Id == "figures").Select(p => $"{p.FileName} {p.Source} {p.Title}").FirstOrDefault());
        Is("all sheets in one page", "1 1", $"{Times(book.ToWebPage(), "<table")} {Times(book.ToWebPage(), "id=\"Plan\"")}");
    }

    // Pasting is written from the documentation: the clipboard is the user's, no question to Excel uses it.
    const string Pasted = """
        Private Function Told(h As Chart) As String
            Dim i As Long
            For i = 1 To h.SeriesCollection.Count
                Told = Told & h.SeriesCollection(i).Name & " " & h.SeriesCollection(i).ChartType & " " & UBound(h.SeriesCollection(i).Values) & ";"
            Next
        End Function
        Public Sub Cells()
            Dim s As Worksheet, h As Chart, v As Variant
            Set s = Worksheets(1)
            Set h = s.ChartObjects.Add(300, 10, 320, 200).Chart
            h.ChartType = 51: h.SetSourceData s.Range("A1:B5"), 2
            s.Range("C1:C5").Copy: h.SeriesCollection.Paste 2, True, False, False, True
            Debug.Print Told(h)
            s.Range("A1:A5,D1:D5").Copy: h.SeriesCollection.Paste 2, True, True, True, True
            v = h.SeriesCollection(1).XValues: Debug.Print Told(h) & v(1)
            s.Range("E1:E5").Copy: h.Paste
            Debug.Print Told(h)
            s.Range("B6:E6").Copy: h.SeriesCollection.Paste 2, False, False, False, False
            Debug.Print Told(h)
        End Sub
        Public Sub Charts()
            Dim s As Worksheet, h As Chart, g As Chart
            Set s = Worksheets(1): Set h = s.ChartObjects(1).Chart
            Set g = s.ChartObjects.Add(300, 300, 320, 200).Chart
            s.Range("A1:C5").Copy: g.Paste
            g.SeriesCollection(2).ChartType = 4: g.SeriesCollection(2).Format.Line.ForeColor.RGB = 255
            Do While h.SeriesCollection.Count > 1: h.SeriesCollection(2).Delete: Loop
            s.ChartObjects(2).Copy
            h.Paste -4123: Debug.Print Told(h)
            h.Paste -4122: Debug.Print Told(h) & h.SeriesCollection(2).Format.Line.ForeColor.RGB
            Do While h.SeriesCollection.Count > 0: h.SeriesCollection(1).Delete: Loop
            h.Paste: Debug.Print Told(h) & h.SeriesCollection(2).Format.Line.ForeColor.RGB
        End Sub
        Public Sub Pictures()
            Dim s As Worksheet, h As Chart
            Set s = Worksheets(1): Set h = s.ChartObjects(1).Chart
            s.Shapes.AddShape(9, 10, 200, 30, 20).Copy
            h.SeriesCollection(1).Paste: Debug.Print h.SeriesCollection(1).Format.Fill.Type
            h.SeriesCollection(2).MarkerStyle = 1: h.SeriesCollection(2).Paste: Debug.Print h.SeriesCollection(2).MarkerStyle
            s.Range("A1:B2").CopyPicture: h.SeriesCollection(1).Points(3).Paste: Debug.Print h.SeriesCollection(1).Points(3).Format.Fill.Type
            On Error Resume Next
            s.Range("A1:B2").Copy: h.SeriesCollection(1).Paste: Debug.Print Err.Number: Err.Clear
            Application.CutCopyMode = False: h.Paste: Debug.Print Err.Number: Err.Clear
        End Sub
        Public Sub Kinds()
            Dim s As Worksheet, h As Chart, g As Chart
            Set s = Worksheets(1): Set h = s.ChartObjects(2).Chart
            Application.AddChartAutoFormat h, "Mine", "columns and a line"
            Application.SetDefaultChart "Mine"
            s.Range("A1:C5").Select
            Set g = s.Shapes.AddChart.Chart: Debug.Print Told(g)
            Application.SetDefaultChart 65: Set g = s.Shapes.AddChart.Chart: Debug.Print Told(g)
            g.ApplyCustomType 22, "Mine": Debug.Print Told(g)
            Application.DeleteChartAutoFormat "Mine"
            On Error Resume Next
            Application.DeleteChartAutoFormat "Mine": Debug.Print Err.Number: Err.Clear
            Application.SetDefaultChart 21: Set g = s.Shapes.AddChart.Chart: Debug.Print Told(g)
        End Sub
        """;

    void IntoCharts()
    {
        var host = new Host { Allows = true };
        var excel = new ExcelApplication(host);
        var book = Book("", "", Pasted);
        var sheet = book.Sheets[0];
        foreach (var (column, name, values) in new[] { (1, "North", new[] { 5, 8, 3, 6 }), (2, "South", [7, 4, 9, 5]), (3, "West", [3, 6, 5, 2]), (4, "East", [2, 3, 4, 7]) })
        {
            sheet[0, column] = name;
            for (var i = 0; i < 4; i++)
                (sheet[i + 1, 0], sheet[i + 1, column], sheet[5, column]) = ($"Q{i + 1}", values[i], column);
        }
        excel.Open(book);
        excel.EnableMacros(book);
        Wait(excel.RunAsync("Cells"));
        Is("copied cells are more series, or more points", "North 51 4;South 51 4;;North 51 4;South 51 4;West 51 4;Q1;North 51 4;South 51 4;West 51 4;East 51 4;;North 51 5;South 51 5;West 51 5;East 51 5;;", host.Said());
        Wait(excel.RunAsync("Charts"));
        Is("of a copied chart its series, its looks, or both", "North 51 5;North 51 4;South 51 4;;North 51 5;North 4 4;South 51 4;255;North 51 4;South 4 4;255;", host.Said());
        Wait(excel.RunAsync("Pictures"));
        Is("objects and pictures fill what they are pasted into, cells do not", " 6 ;-4147 ; 6 ; 1004 ; 1004 ;", host.Said());
        Wait(excel.RunAsync("Kinds"));
        Is("the kind charts begin with, and one of the user's own", "North 51 4;South 4 4;;North 65 4;South 65 4;;North 51 4;South 4 4;; 1004 ;North 51 4;South 51 4;;", host.Said());

        var chart = sheet.Charts.ElementAt(1);
        var template = ChartTemplate.Open(chart.ToTemplate().ToArray());
        Is("a template of two kinds", ChartKind.Other, template.Kind);
        var other = sheet.AddChart(ChartKind.Pie, "A1:D5", 10, 600, 300, 200);
        other.Title = "Its own";
        other.Apply(template);
        Is("another chart takes it over with its cells", "Column North, Line South, Column West", string.Join(", ", other.Series.Select(s => $"{s.Kind} {s.Name}")));
        Is("and gives up the title the template has none for", true, other.Title == null);
        chart.Title = "Of the template";
        other.Title = "Its own";
        other.Apply(chart.ToTemplate());
        Is("or keeps its words", "Its own", other.Title);
        Refused<InvalidDataException>("a file that is no template", () => ChartTemplate.Open("no template"u8.ToArray()));
        using var again = Workbook.Open(book.ToArray());
        Is("all kept in the file", "Column North, Line South, Column West", string.Join(", ", again.Sheets[0].Charts.Last().Series.Select(s => $"{s.Kind} {s.Name}")));
    }

    static int Times(string text, string part) => text.Split(part).Length - 1;
}
