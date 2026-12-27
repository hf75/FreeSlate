using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What the mouse does on slicers and timelines: the same presses and drags at the same places of a window as were sent to
/// Excel's as messages, with what its slicers and timelines said after each of them. And what the scripts of questions/make
/// cannot say of slicers: where the engine refuses what Excel makes, or does otherwise for a reason, and filters of OLAP
/// sources, which only a server could make.
/// </summary>
public sealed class SlicerSteps : SmallSteps
{
    public override string Name => "slicers";

    public override void Run(string folder)
    {
        Items();
        OutOfDate();
        Columns();
        Scrolling();
        Protected();
        Shared();
        Periods();
        Levels();
        Grips();
        Fonts();
        Styles();
        Refusals();
        Olap();
    }

    /// <summary>A sheet "Data" with the table Sales of forty rows, a sheet "Pivot" and a sheet "Out" for what shows them.</summary>
    static Workbook Book()
    {
        var book = Workbook.Create("Data", "Pivot", "Out");
        var sheet = book.Sheets[0];
        string[] heads = ["Region", "Product", "Date", "Qty", "Note"];
        for (var c = 0; c < heads.Length; c++)
            sheet[0, c] = heads[c];
        string[] regions = ["North", "South", "East", "West", "North", "South", "Center"];
        string[] products = ["Pens", "Paper", "Beads", "Ink", "Rulers", "Tape", "Clips", "Glue", "Folders", "Staples", "Chalk", "Labels"];
        var start = new DateTime(2023, 11, 15);
        for (var r = 1; r <= 40; r++)
        {
            sheet[r, 0] = regions[r * 5 % 7];
            sheet[r, 1] = products[r * 7 % 12];
            sheet[r, 2] = start.AddDays(r * 13).ToOADate();
            sheet[r, 3] = r * 3 % 11 + 1;
            if (r % 4 != 0)
                sheet[r, 4] = "n" + (r % 5).ToString(CultureInfo.InvariantCulture);
        }
        sheet.Format("C2:C41", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        sheet.AddTable("A1:E41", "Sales");
        return book;
    }

    /// <summary>The report First: the products on the rows, the sums of Qty beside them. Its timelines are German as those of the Excel asked: their tiles are as wide as the names of the months there.</summary>
    static PivotTable Report(Workbook book)
    {
        book.Culture = Culture.Get("de-DE");
        var table = book.Sheets[1].AddPivotTable("A5", "Sales", "First");
        table.AddRowField("Product");
        table.AddDataField("Qty");
        return table;
    }

    static string Chosen(SlicerCache cache) => cache.IsFiltered ? string.Join(" ", cache.Items.Where(i => i.Chosen).Select(i => i.Caption)) : "all";

    static string Day(DateTime? day) => day is { } d ? d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "";

    static string Period(TimelineCache cache) => cache.IsFiltered ? Day(cache.Start) + " " + Day(cache.End) : "all";

    // The items of a slicer at 15 and 15 points begin 71 pixels below the window's top, one is 25 high, the next one 3 below.
    static int Row(int item) => 71 + 28 * item + 12;

    /// <summary>A slicer whose table shows no filter buttons any more: it has no items, a bar says so, and the button in the bar brings them back (measured).</summary>
    void OutOfDate()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var table = book.Sheets[0].Tables.First();
        var slicer = sheet.AddSlicer(table, "Region", 15, 15);
        slicer.Cache.Choose("East");
        Is("not out of date", (false, 5), (slicer.Cache.IsOutOfDate, slicer.Items.Count));
        slicer.Cache.Refresh();
        Is("nothing to bring back", "East", Chosen(slicer.Cache));
        table.RemoveAutoFilter();
        Is("out of date", (true, 0, 0), (slicer.Cache.IsOutOfDate, slicer.Items.Count, Enumerable.Range(1, 40).Count(r => book.Sheets[0].IsRowHidden(r))));
        slicer.Cache.ClearFilter();
        Is("clearing it does nothing", true, slicer.Cache.IsOutOfDate);
        static IEnumerable<string> Words(IEnumerable<SceneItem> items) => items.SelectMany(i => i switch { TextItem text => [text.Text], IHoldsItems inner => Words(inner.Items), _ => Enumerable.Empty<string>() });
        var window = new SheetWindow(sheet, 1400, 800);
        Is("the bar", "Region|Out of date|Refresh", string.Join('|', Words(window.Paint().Items).Where(w => w.Any(char.IsLower))));
        Is("on paper it has no button", "Region|Out of date", string.Join('|', book.Pages("Out").SelectMany(p => Words(p.Items)).Where(w => w.Any(char.IsLower))));
        Is("where an item was", WindowPart.Drawing, window.HitTest(140, Row(3)).Part);
        Is("over the button in the bar", WindowPart.RefreshButton, window.HitTest(195, 83).Part);
        Is("beside it", WindowPart.Drawing, window.HitTest(120, 83).Part);
        Is("a click beside it", (false, true), (window.Click(120, 83), slicer.Cache.IsOutOfDate));
        book.Culture = Culture.Get("de-DE");
        Is("the bar in German", "Region|Veraltet", string.Join('|', Words(window.Paint().Items).Where(w => w.Any(char.IsLower))));
        Is("a click on the button", (true, false), (window.Click(195, 83), slicer.Cache.IsOutOfDate));
        Is("the items are back, all chosen", (5, "all"), (slicer.Items.Count, Chosen(slicer.Cache)));
        Is("the bar is gone", WindowPart.SlicerItem, window.HitTest(195, 83).Part);
        // A narrow one: the word is cut, the button stays.
        slicer.Columns = 1;
        table.RemoveAutoFilter();
        slicer.ShowHeader = false;
        Is("without a header the bar begins at the top", (WindowPart.RefreshButton, WindowPart.Drawing), (window.HitTest(195, 56).Part, window.HitTest(195, 83).Part));
    }

    /// <summary>Clicks on items, with the button for several items and without.</summary>
    void Items()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var slicer = sheet.AddSlicer(book.Sheets[0].Tables.First(), "Region", 15, 15);
        var window = new SheetWindow(sheet, 1400, 800);
        var all = "Center East North South West";
        Is("the items", all, string.Join(" ", slicer.Items.Select(i => i.Caption)));
        Is("over an item", (WindowPart.SlicerItem, "East"), window.HitTest(140, Row(1)) is var hit ? (hit.Part, hit.Item?.Caption) : default);
        Is("over the button for several items", WindowPart.SeveralButton, window.HitTest(186, 52).Part);
        Is("over the button that clears", WindowPart.ClearButton, window.HitTest(217, 52).Part);
        Is("over the caption", WindowPart.Drawing, window.HitTest(80, 52).Part);

        void Press(string what, string chosen, double x, double y, double? toX = null, double? toY = null, bool answers = true, bool control = false, bool shift = false)
        {
            Is(what + " answers", answers, window.Drag(x, y, toX ?? x, toY ?? y, control, shift));
            Is(what, chosen, Chosen(slicer.Cache));
        }

        Press("East", "East", 140, Row(1));
        Press("East again", "East", 140, Row(1));
        Press("South", "South", 140, Row(3));
        Is("rows hidden", 28, Enumerable.Range(1, 40).Count(r => book.Sheets[0].IsRowHidden(r)));
        Press("North", "North", 140, Row(2));
        Press("from East to South", "East North South", 140, Row(1), 140, Row(3));
        Press("from West to North", "North South West", 140, Row(4), 140, Row(2));
        Press("the button for several items", "North South West", 186, 52);
        Press("East beside them", "East North South West", 140, Row(1));
        Press("East again", "North South West", 140, Row(1));
        Press("West no more", "North South", 140, Row(4));
        Press("North no more", "South", 140, Row(2));
        Press("South, the last one, no more", "all", 140, Row(3));
        Press("from Center to North", "South West", 140, Row(0), 140, Row(2));
        Press("the button for several items let go", "South West", 186, 52);
        Press("the button that clears", "all", 217, 52);
        Is("rows hidden no more", 0, Enumerable.Range(1, 40).Count(r => book.Sheets[0].IsRowHidden(r)));
        Press("the button that clears again", "all", 217, 52);
        Press("the caption", "all", 80, 52, answers: false);
        Press("below the items", "all", 140, 260, answers: false);
        Press("between two items", "all", 140, 71 + 26, answers: false);
        // These are what Excel's documentation says: no message carried the keys to it.
        Press("Center", "Center", 140, Row(0));
        Press("South with Ctrl", "Center South", 140, Row(3), control: true);
        Press("Center with Ctrl", "South", 140, Row(0), control: true);
        Press("East", "East", 140, Row(1));
        Press("South with Shift", "East North South", 140, Row(3), shift: true);

        // The mouse over a slicer shows by another button; one that only moves over cells does not.
        window.Pointer = (800, 500);
        Is("the mouse over cells", false, window.PointerShows);
        window.Pointer = (140, Row(1));
        Is("the mouse over an item", true, window.PointerShows);
        window.Pointer = null;
        Is("the mouse gone from an item", true, window.PointerShows);
    }

    /// <summary>The scroll bar and the wheel.</summary>
    void Scrolling()
    {
        using var book = Book();
        var (sheet, table) = (book.Sheets[2], book.Sheets[0].Tables.First());
        var dates = sheet.AddSlicer(table, "Date", 15, 15);
        var columns = sheet.AddSlicer(table, "Date", 335, 15, 200, name: "Three");
        columns.Columns = 3;
        var window = new SheetWindow(sheet, 1400, 800);
        string First(double x) => window.HitTest(x, Row(0)).Item?.Caption ?? "";
        string Item(int index) => dates.Items[index].Caption;
        // Eight of the forty rows are in sight.
        Is("over the scroll bar", WindowPart.ScrollBar, window.HitTest(219, 270).Part);
        foreach (var (what, y, row) in new[] { ("beside the thumb", 270, 8), ("beside it again", 270, 16), ("above it", 100, 8), ("the lower arrow", 285, 9), ("the upper arrow", 80, 8) })
        {
            window.Click(219, y);
            Is(what, Item(row), First(140));
        }
        Is("nothing chosen by it", false, dates.Cache.IsFiltered);
        Is("the wheel over the cells", false, window.Wheel(900, 300, 1));
        // Three columns: fourteen rows, of which eight are in sight. Three rows a notch, not beyond the last first one.
        window.Wheel(500, 150, 1);
        Is("a notch of the wheel", Item(9), First(500));
        window.Wheel(500, 150, 1);
        Is("another one", Item(18), First(500));
        window.Wheel(500, 150, -1);
        Is("one back", Item(9), First(500));
        // What the window scrolled is not in the file, whose first item it begins with where that is changed.
        Is("the first item in the file", 0, columns.FirstItem);
        columns.FirstItem = 15;
        Is("another first item", Item(15), First(500));
    }

    /// <summary>A locked slicer on a protected sheet does not answer; one not locked does.</summary>
    void Protected()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var slicer = sheet.AddSlicer(book.Sheets[0].Tables.First(), "Region", 15, 15);
        slicer.Cache.Choose("East", "South");
        sheet.Protect();
        var window = new SheetWindow(sheet, 1400, 800);
        Is("a locked slicer answers", false, window.Click(140, Row(0)));
        Is("a locked slicer", "East South", Chosen(slicer.Cache));
        sheet.Unprotect();
        slicer.Drawing.Locked = false;
        sheet.Protect();
        Is("a slicer not locked answers", true, window.Click(140, Row(0)));
        Is("a slicer not locked", "Center", Chosen(slicer.Cache));
        // Where the table is, the sheet's protection has to allow filters.
        book.Sheets[0].Protect();
        Refused<InvalidOperationException>("a table on a protected sheet", () => window.Click(140, Row(1)));
        Is("after it", "Center", Chosen(slicer.Cache));
        // A damaged file may say nothing of the lock and of printing: the usual holds then.
        var part = book.Package.FirstRelationship(sheet.Part!, "drawing")!.Target;
        var drawing = book.Parts.Read(part);
        drawing.Descendants().First(e => e.Name.LocalName == "clientData").Remove();
        book.Parts.Write(part, drawing);
        Is("a slicer without a word on its lock", (true, true), (slicer.Drawing.Locked, slicer.Drawing.Prints));
        Is("a click on it", false, window.Click(140, Row(2)));
    }

    /// <summary>In a shared workbook slicers and timelines are not changed, used or deleted; styles for them can be made (measured).</summary>
    void Shared()
    {
        using var book = Book();
        book.Tables.First().ConvertToRange();
        var report = book.Sheets[1].AddPivotTable("A5", "Data!A1:E41", "First");
        report.AddRowField("Region");
        report.AddDataField("Qty");
        var sheet = book.Sheets[2];
        var slicer = sheet.AddSlicer(report, "Region", 10, 10);
        var timeline = sheet.AddTimeline(report, "Date", 200, 10);
        book.Share();
        Refused<InvalidOperationException>("shared: a caption", () => slicer.Caption = "Other");
        Refused<InvalidOperationException>("shared: the columns", () => slicer.Columns = 2);
        Refused<InvalidOperationException>("shared: a style", () => slicer.StyleName = "SlicerStyleDark1");
        Refused<InvalidOperationException>("shared: a choice", () => slicer.Cache.Choose("East"));
        Refused<InvalidOperationException>("shared: the order", () => slicer.Cache.SortOrder = SlicerSortOrder.Descending);
        Refused<InvalidOperationException>("shared: a filter more", () => sheet.AddSlicer(report, "Product", 10, 220));
        Refused<InvalidOperationException>("shared: a period", () => timeline.Cache.SetRange(new DateTime(2024, 3, 1), new DateTime(2024, 4, 30)));
        Refused<InvalidOperationException>("shared: a level", () => timeline.Level = TimelineLevel.Years);
        Refused<InvalidOperationException>("shared: a report let go", () => slicer.Cache.RemovePivotTable(report));
        Refused<InvalidOperationException>("shared: a slicer deleted", slicer.Delete);
        Refused<InvalidOperationException>("shared: a filter deleted", timeline.Cache.Delete);
        Is("shared: all is there still", (1, 1, 2), (book.SlicerCaches.Count, book.TimelineCaches.Count, sheet.Drawings.Count));
        book.AddSlicerStyle("Mine");
        book.DefaultSlicerStyle = "SlicerStyleDark2";
        Is("shared: styles are made", ("Mine", "SlicerStyleDark2"), (book.Styles.SlicerStyle("Mine")!.Name, book.DefaultSlicerStyle));
        book.StopSharing();
        slicer.Cache.Choose("East");
        Is("shared no longer", "East", Chosen(slicer.Cache));
    }

    /// <summary>Clicks on a timeline.</summary>
    void Periods()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var timeline = sheet.AddTimeline(Report(book), "Date", 10, 10, 262, 108);
        var window = new SheetWindow(sheet, 1400, 800);
        Is("scrolled to the end", "2025-05-08", Day(timeline.ScrollPosition));
        Is("over a tile", (WindowPart.TimelineTile, "2025-08-01"), window.HitTest(170, 136) is var hit ? (hit.Part, Day(hit.Day)) : default);
        Is("over the level", WindowPart.TimelineLevel, window.HitTest(340, 74).Part);

        void Press(string what, string period, double x, double y, double? toX = null, double? toY = null, bool answers = true)
        {
            Is(what + " answers", answers, window.Drag(x, y, toX ?? x, toY ?? y));
            Is(what, period, Period(timeline.Cache));
        }

        Press("a tile", "2025-08-01 2025-08-31", 170, 136);
        Press("another tile", "2025-10-01 2025-10-31", 260, 136);
        Press("over tiles", "2025-06-01 2025-11-30", 120, 136, 300, 136);
        Press("the right arrow", "2025-06-01 2025-11-30", 373, 160);
        Press("the left arrow", "2025-06-01 2025-11-30", 53, 160);
        Press("right of the thumb", "2025-06-01 2025-11-30", 330, 160);
        Press("left of the thumb", "2025-06-01 2025-11-30", 80, 160);
        Press("the button that clears", "all", 371, 45);
        Press("a tile further left", "2024-12-01 2024-12-31", 170, 136);
        Is("the scroll position in the file", "2024-10-01", Day(timeline.ScrollPosition));
        Press("the caption", "2024-12-01 2024-12-31", 80, 45, answers: false);
        // Of the tile at the right, May 2025, only a part is in sight.
        Press("from a tile to one cut off", "2025-01-01 2025-05-31", 187, 136, 375, 136);
        Press("from a tile out of the timeline", "2025-01-01 2025-05-31", 187, 136, 420, 136);
        Press("from a tile up to the caption", "2025-01-01 2025-03-31", 187, 136, 260, 45);
        Press("from a tile far down", "2025-01-01 2025-03-31", 187, 136, 260, 300);
    }

    /// <summary>Other levels: a period of which nothing would be in sight then is shown, all else leaves the place, as in Excel's window.</summary>
    void Levels()
    {
        using var book = Book();
        var timeline = book.Sheets[2].AddTimeline(Report(book), "Date", 10, 10, 262, 108);
        var (years, quarters, months, days) = (TimelineLevel.Years, TimelineLevel.Quarters, TimelineLevel.Months, TimelineLevel.Days);
        void Level(string what, string scrolled, params TimelineLevel[] levels)
        {
            foreach (var level in levels)
            {
                timeline.Level = level;
                Is($"{what}: {level}", scrolled, Day(timeline.ScrollPosition));
            }
        }
        Level("no period", "2025-05-08", days, months, quarters, months, years, months, days, years, days, months);
        timeline.Cache.SetRange(new DateTime(2024, 5, 1), new DateTime(2024, 5, 31));
        Is("a period", "2024-01-18", Day(timeline.ScrollPosition));
        Level("a period in sight", "2024-01-18", quarters);
        Level("a period out of sight", "2024-05-11", days, months);
        timeline.Cache.ClearFilter();
        Level("no period any more", "2024-05-11", months, quarters, days, months);
        // The tiles of a level left behind the last ones: a period brings the timeline back.
        timeline.Level = years;
        timeline.ScrollPosition = new DateTime(2025, 5, 8);
        timeline.Cache.SetRange(new DateTime(2024, 1, 1), new DateTime(2024, 6, 30));
        Is("a period before the place", "2023-01-01", Day(timeline.ScrollPosition));
    }

    /// <summary>Drags over a slicer of three columns: the items between the first and the last one, as one reads them.</summary>
    void Columns()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var slicer = sheet.AddSlicer(book.Sheets[0].Tables.First(), "Product", 15, 15, 300);
        slicer.Columns = 3;
        var window = new SheetWindow(sheet, 1400, 800);
        var items = slicer.Items.Select(i => i.Caption).ToList();
        static int Column(int column) => 54 + 128 * column + 60;
        foreach (var (what, x, y, toX, toY, first, last) in new[]
        {
            ("one item", Column(0), Row(0), Column(0), Row(0), 0, 0),
            ("down to the right", Column(0), Row(0), Column(2), Row(1), 0, 5),
            ("down", Column(1), Row(0), Column(1), Row(2), 1, 7),
            ("down to the left", Column(2), Row(0), Column(0), Row(1), 2, 3),
            ("up to the left", Column(1), Row(2), Column(0), Row(0), 0, 7),
            ("beyond the right side", Column(1), Row(1), 520, Row(1), 4, 5),
            ("below the items", Column(1), Row(1), Column(1), 270, 4, 10),
            ("above the slicer", Column(1), Row(1), Column(1), 40, 1, 4),
            ("below the slicer", Column(1), Row(1), Column(1), 420, 4, 10),
            ("up to the header", Column(1), Row(0), Column(1), 52, 1, 1),
        })
        {
            Is(what + " answers", true, window.Drag(x, y, toX, toY));
            Is(what, string.Join(" ", items.Skip(first).Take(last - first + 1)), Chosen(slicer.Cache));
        }
        Is("from the header to an item answers", false, window.Drag(Column(1), 52, Column(1), Row(2)));
        Is("from the header to an item", items[1], Chosen(slicer.Cache));
    }

    /// <summary>The ends of a period dragged by their grips.</summary>
    void Grips()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var timeline = sheet.AddTimeline(Report(book), "Date", 10, 10, 262, 108);
        var cache = timeline.Cache;
        var window = new SheetWindow(sheet, 1400, 800);

        // The middle of a grip as the window has it.
        double At(bool right)
        {
            var day = right ? cache.End : cache.Start;
            var places = Enumerable.Range(0, 480).Where(x => window.HitTest(x + 0.5, 136.5) is { Part: WindowPart.TimelineHandle } hit && hit.Day == day).ToList();
            return places.Count > 0 ? (places[0] + places[^1]) / 2 : -1;
        }

        void Drag(string what, string period, bool right, int by)
        {
            Is(what + " answers", true, window.Drag(At(right), 136, At(right) + by, 136));
            Is(what, period, Period(cache));
        }

        window.Click(200, 136);
        Is("the grips", (161.0, 211.0), (At(false), At(true)));
        // September is 42 pixels wide and its middle 18 from the grip, that of July as far on the other side.
        foreach (var (by, end) in new[] { (15, "2025-08-31"), (18, "2025-08-31"), (19, "2025-09-30"), (27, "2025-09-30") })
        {
            window.Click(187, 136);
            Drag($"the end {by} pixels on", "2025-08-01 " + end, true, by);
        }
        foreach (var (by, start) in new[] { (-15, "2025-08-01"), (-18, "2025-07-01"), (-28, "2025-07-01") })
        {
            window.Click(187, 136);
            Drag($"the start {-by} pixels back", start + " 2025-08-31", false, by);
        }
        window.Click(187, 136);
        Drag("the end a tile on", "2025-08-01 2025-09-30", true, 42);
        Drag("the end a third of a tile on", "2025-08-01 2025-09-30", true, 15);
        Drag("the end a quarter of a tile back", "2025-08-01 2025-09-30", true, -10);
        Drag("the end a tile back", "2025-08-01 2025-08-31", true, -42);
        Drag("the start a tile back", "2025-07-01 2025-08-31", false, -50);
        Drag("the start behind the end", "2025-08-01 2025-08-31", false, 130);
        Drag("the end before the start", "2025-08-01 2025-08-31", true, -150);
        Drag("the end out of the timeline", "2025-08-01 2025-12-31", true, 220);
        foreach (var (what, period, right, by) in new[]
        {
            ("the end from within a month", "2025-08-01 2025-10-31", true, 42), ("the start from within a month", "2025-07-01 2025-09-30", false, -42),
            ("the start not moved", "2025-08-10 2025-09-20", false, 0), ("the start moved a little", "2025-08-01 2025-09-30", false, 3),
        })
        {
            cache.SetRange(new DateTime(2025, 8, 10), new DateTime(2025, 9, 20));
            Drag(what, period, right, by);
        }
        Is("the wheel over a timeline scrolls the cells", false, window.Wheel(200, 136, 1));
    }

    /// <summary>
    /// Where the tiles of timelines begin whose style writes their labels in other sizes, counted from the first pixel, as in
    /// pictures of Excel's window with a workbook that has the styles: all begin with 1 February 2024 by the file.
    /// </summary>
    void Fonts()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var timeline = sheet.AddTimeline(Report(book), "Date", 9, 10, 325.5, 105);
        var style = book.AddTimelineStyle("Sizes", book.Styles.TimelineStyle("TimeSlicerStyleLight1"));
        timeline.StyleName = style.Name;

        // The first row of the tiles, the first day in sight and the pixels in which the others begin.
        (int Row, string First, string Begins) Seen()
        {
            var window = new SheetWindow(sheet, 1400, 800);
            var row = Enumerable.Range(20, 200).First(y => window.HitTest(100, y + 0.5).Part == WindowPart.TimelineTile);
            var days = Enumerable.Range(20, 500).Select(x => (X: x, window.HitTest(x + 0.5, row + 0.5).Day)).Where(p => p.Day != null).ToList();
            return (row, Day(days[0].Day), string.Join(" ", days.Zip(days.Skip(1)).Where(p => p.First.Day != p.Second.Day).Select(p => p.Second.X - days[0].X)));
        }

        foreach (var (level, size, bold, first, begins) in new[]
        {
            (TimelineLevel.Months, 7.0, false, "2024-02-01", "32 68 102 137 171 206 241 275 310 344 379 414"), (TimelineLevel.Months, 8, false, "2024-02-01", "36 76 114 153 191 230 269 307 347 385"),
            (TimelineLevel.Months, 14, false, "2024-02-01", "61 128 192 258 322 388"), (TimelineLevel.Months, 14, true, "2024-02-01", "63 132 198 266 332 400"), (TimelineLevel.Months, 20, false, "2024-02-01", "85 176 264 354"),
            // Not all quarters have room, so that the first one in sight is the one the file says; all years have. Of March and April nothing would be seen with the first days of February.
            (TimelineLevel.Quarters, 14, false, "2024-01-01", "32 80 129 178 226 275 324"), (TimelineLevel.Years, 14, false, "2023-01-01", "80 160"),
            (TimelineLevel.Days, 10, false, "2024-03-25", "32 64 96 128 160 192 224 256 288 320 352 384 416"),
        })
        {
            style.Format(SlicerStylePart.PeriodLabel2, new FormatChange { FontSize = size, Bold = bold });
            timeline.Level = level;
            if (level == TimelineLevel.Days)
                timeline.Cache.SetRange(new DateTime(2024, 3, 1), new DateTime(2024, 4, 30));
            timeline.ScrollPosition = new DateTime(2024, 2, 1);
            var seen = Seen();
            Is($"{level} of {size.ToString(CultureInfo.InvariantCulture)} points", (first, begins), (seen.First, seen.Begins));
        }

        // Without a caption the header is as low as its button lets it be, where a file says none it shows the field's name.
        var row = Seen().Row;
        timeline.Caption = "";
        Is("without a caption", (row - 4, ""), (Seen().Row, timeline.Caption));
    }

    /// <summary>Styles of the workbook's own: made, changed, given, taken back and written.</summary>
    void Styles()
    {
        using var book = Book();
        var sheet = book.Sheets[2];
        var table = book.Sheets[0].Tables.First();
        var usual = sheet.AddSlicer(table, "Region", 15, 15);
        var (red, blue) = (StyleColor.FromRgb(0xFF0000), StyleColor.FromRgb(0x0000FF));
        string Look(string name, SlicerStylePart part) => book.Styles.SlicerStyle(name)?[part] is not { } look ? "none"
            : $"{(look.Bold is { } bold ? bold ? "bold " : "plain " : "")}{look.FontSize?.ToString(CultureInfo.InvariantCulture) ?? "-"} {(look.FontColor is { } font ? font.Argb.ToString("X8", CultureInfo.InvariantCulture) : "-")} {(look.Fill == null ? "-" : "filled")}";

        book.History.Begin("a style");
        var mine = book.AddSlicerStyle("Mine");
        Refused<InvalidOperationException>("a name twice", () => book.AddSlicerStyle("mine"));
        Refused<InvalidOperationException>("a name twice, for timelines", () => book.AddTimelineStyle("MINE"));
        mine.Format(SlicerStylePart.Header, new FormatChange { Bold = true, FontSize = 20 });
        // A change leaves what it does not say.
        mine.Format(SlicerStylePart.Header, new FormatChange { FontColor = red });
        Is("a part changed twice", "bold 20 FFFF0000 -", Look("Mine", SlicerStylePart.Header));
        book.History.Begin("the usual style");
        book.DefaultSlicerStyle = "Mine";
        var other = sheet.AddSlicer(table, "Product", 200, 15);
        // A slicer in the usual style names none; those there are when that changes keep theirs.
        Is("the usual style, that of a new slicer and of one from before", ("Mine", null, "SlicerStyleLight1"), (book.DefaultSlicerStyle, other.StyleName, usual.StyleName));
        Is("its height by the header's font", 213.75, other.Drawing.Height);
        book.History.Begin("a copy");
        var copy = book.AddSlicerStyle("Copy", book.Styles.SlicerStyle("SlicerStyleDark2"));
        copy.Format(SlicerStylePart.Header, null);
        copy.Format(SlicerStylePart.SelectedItemWithData, new FormatChange { FontColor = blue });
        Is("a copy without a header's look", "none", Look("Copy", SlicerStylePart.Header));
        Is("a copy with letters of its own", "- FF0000FF filled", Look("Copy", SlicerStylePart.SelectedItemWithData));
        usual.StyleName = "Copy";
        book.History.Begin("a style gone");
        book.DeleteSlicerStyle(mine);
        Is("a style gone", ("none", "SlicerStyleLight1", null), (Look("Mine", SlicerStylePart.Header), book.DefaultSlicerStyle, sheet.Slicer("Product")!.StyleName));
        Refused<InvalidOperationException>("a style gone twice", () => book.DeleteSlicerStyle(mine));
        book.History.Undo();
        Is("it is back", ("bold 20 FFFF0000 -", "Mine", null), (Look("Mine", SlicerStylePart.Header), book.DefaultSlicerStyle, sheet.Slicer("Product")!.StyleName));
        using (var read = Workbook.Open(book.ToArray()))
        {
            Is("written and read again", ("Mine", null, "Copy", "Copy Mine"), (read.DefaultSlicerStyle, read.Sheets[2].Slicer("Product")!.StyleName, read.Sheets[2].Slicer("Region")!.StyleName,
                string.Join(" ", read.Styles.SlicerStyles.Select(s => s.Name).Order(StringComparer.Ordinal))));
        }
        Is("saving is no step", "a copy, the usual style, a style", string.Join(", ", book.History.Steps));
        book.History.Undo();
        book.History.Undo();
        book.History.Undo();
        Is("all taken back", (0, "SlicerStyleLight1", null), (book.Styles.SlicerStyles.Count, book.DefaultSlicerStyle, sheet.Slicer("Region")!.StyleName));
        for (var i = 0; i < 4; i++)
            book.History.Redo();
        Is("all done again", ("none", "SlicerStyleLight1", "Copy"), (Look("Mine", SlicerStylePart.Header), book.DefaultSlicerStyle, sheet.Slicer("Region")!.StyleName));

        // A timeline is as high as the usual style's fonts ask, and gives a header it gets back the room that has.
        var report = Report(book);
        var big = book.AddTimelineStyle("Big");
        big.Format(SlicerStylePart.Header, new FormatChange { FontSize = 20 });
        book.DefaultTimelineStyle = "Big";
        var timeline = sheet.AddTimeline(report, "Date", 10, 250);
        Is("the height of a timeline", 107.25, timeline.Drawing.Height);
        timeline.ShowHeader = false;
        Is("without its header", 72.0, timeline.Drawing.Height);
        timeline.ShowHeader = true;
        Is("with it again", 107.25, timeline.Drawing.Height);
        Refused<ArgumentException>("a style of slicers for a timeline", () => timeline.StyleName = "Copy");
    }

    /// <summary>What the engine refuses though Excel does it, or does for a reason of its own.</summary>
    void Refusals()
    {
        using var book = Book();
        var (sheet, table) = (book.Sheets[2], Report(book));
        table.AddCalculatedField("Twice", "=Qty*2");
        Refused<InvalidOperationException>("a slicer of a calculated field", () => sheet.AddSlicer(table, "Twice", 10, 10));
        Refused<ArgumentException>("a slicer of what the sums are called", () => sheet.AddSlicer(table, table.Definition.DataFields[0].Name, 10, 10));
        // Excel makes timelines of fields of texts and numbers where a program asks for them; its dialog offers dates alone.
        Refused<InvalidOperationException>("a timeline of texts", () => sheet.AddTimeline(table, "Region", 10, 10));
        Refused<InvalidOperationException>("a timeline of numbers", () => sheet.AddTimeline(table, "Qty", 10, 10));
        Is("nothing made", (0, 0), (book.TimelineCaches.Count, book.Names.Count));
        // Excel takes the name of one of its own styles for a new one, and does not come back from making it one of slicers.
        Refused<InvalidOperationException>("a style with the name of one of Excel's", () => book.AddSlicerStyle("SlicerStyleLight1"));
        Refused<InvalidOperationException>("a format of one of Excel's styles", () => book.Styles.SlicerStyle("SlicerStyleLight1")!.Format(SlicerStylePart.Whole, null));
        Refused<ArgumentException>("the tiles of a slicer", () => book.AddSlicerStyle("Mine").Format(SlicerStylePart.SelectedTimeBlock, null));
        Refused<ArgumentException>("a slicer in a style of timelines", () => sheet.AddSlicer(table, "Region", 10, 10).StyleName = "TimeSlicerStyleLight1");
        // A period the report is filtered by stays in both; Excel's report shows all rows again while the timeline has the period.
        var dates = book.Sheets[1].AddPivotTable("G5", "Sales", "Dates");
        dates.AddRowField("Date");
        dates.AddDataField("Qty");
        dates.Field("Date")!.FilterDates(PivotDateFilter.Between, new DateTime(2024, 1, 1), new DateTime(2024, 6, 30));
        var timeline = sheet.AddTimeline(dates, "Date", 10, 250);
        Is("the period of a report before it had a timeline", "2024-01-01 2024-06-30", Period(timeline.Cache));
        Is("its level", TimelineLevel.Quarters, timeline.Level);
        Is("the rows of the report", 14, Enumerable.Range(5, 60).TakeWhile(r => book.Sheets[1][r, 6] is { Kind: ValueKind.Number }).Count());
        timeline.Cache.ClearFilter();
        Is("the period cleared", "all", Period(timeline.Cache));
    }

    /// <summary>A slicer of an OLAP source as a file has it: its items are read, and nothing of its filter is changed.</summary>
    void Olap()
    {
        byte[] file;
        using (var book = Book())
        {
            book.Sheets[2].AddSlicer(Report(book), "Region", 15, 15);
            Change(book, "/slicerCaches/", root =>
            {
                var name = root.Name.Namespace;
                root.SetAttributeValue("sourceName", "[Sales].[Region]");
                XElement Item(string text, bool data = true) => new(name + "i", new XAttribute("n", $"[Sales].[Region].&[{text}]"), new XAttribute("c", text), data ? null : new XAttribute("nd", "1"));
                root.Element(name + "data")!.ReplaceNodes(new XElement(name + "olap", new XAttribute("pivotCacheId", "1"),
                    new XElement(name + "levels", new XAttribute("count", "2"),
                        new XElement(name + "level", new XAttribute("uniqueName", "[Sales].[Region].[(All)]"), new XAttribute("sourceCaption", "(All)"), new XAttribute("count", "0")),
                        new XElement(name + "level", new XAttribute("uniqueName", "[Sales].[Region].[Region]"), new XAttribute("sourceCaption", "Region"), new XAttribute("count", "3"),
                            new XElement(name + "ranges", new XElement(name + "range", new XAttribute("startItem", "0"), Item("East"), Item("West"), Item("North", data: false))))),
                    new XElement(name + "selections", new XAttribute("count", "1"), new XElement(name + "selection", new XAttribute("n", "[Sales].[Region].&[West]")))));
            });
            Change(book, "/slicers/", root => root.Elements().Single().SetAttributeValue("level", "1"));
            file = book.ToArray();
        }

        static void Change(Workbook book, string folder, Action<XElement> change)
        {
            var part = book.Package.PartNames.Single(n => n.Contains(folder, StringComparison.Ordinal));
            var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(book.Package.ReadBytes(part)).TrimStart('\uFEFF'));
            change(document.Root!);
            book.Package.Replace(part, System.Text.Encoding.UTF8.GetBytes(document.ToString()));
        }

        using var read = Workbook.Open(file);
        var slicer = read.Sheets[2].Slicers.Single();
        Is("of an OLAP source", (true, "Region"), (slicer.Cache.IsOlap, slicer.Cache.Levels[^1]));
        Is("its items", "East- West+ North-!", string.Join(" ", slicer.Items.Select(i => i.Caption + (i.Chosen ? "+" : "-") + (i.HasData ? "" : "!"))));
        Is("the server's name of an item", "[Sales].[Region].&[West]", slicer.Items[1].UniqueName);
        Is("filtered", true, slicer.Cache.IsFiltered);
        Refused<InvalidOperationException>("choosing", () => slicer.Cache.Choose("East"));
        Refused<InvalidOperationException>("clearing", slicer.Cache.ClearFilter);
        Refused<InvalidOperationException>("another order", () => slicer.Cache.SortOrder = SlicerSortOrder.Descending);
        var window = new SheetWindow(read.Sheets[2], 1400, 800);
        Refused<InvalidOperationException>("a click", () => window.Click(140, Row(0)));
        // How it looks can be changed.
        slicer.Caption = "Regions";
        slicer.Columns = 2;
        using var again = Workbook.Open(read.ToArray());
        Is("written and read again", ("Regions", 2, "East- West+ North-!"), again.Sheets[2].Slicers.Single() is var kept
            ? (kept.Caption, kept.Columns, string.Join(" ", kept.Items.Select(i => i.Caption + (i.Chosen ? "+" : "-") + (i.HasData ? "" : "!")))) : default);
    }
}
