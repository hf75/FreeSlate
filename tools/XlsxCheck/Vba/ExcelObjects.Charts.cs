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

    static int Times(string text, string part) => text.Split(part).Length - 1;
}
