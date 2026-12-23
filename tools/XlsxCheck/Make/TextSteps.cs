using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

/// <summary>
/// Sheets from right to left, the reading order of cells, turned texts, phonetic guides and the effects of fonts without
/// Excel: the window's places turned round, the signs of a text where they are drawn, guides that follow their cells.
/// What Excel does was measured (questions/make/21-angles and 21-texts, the workbooks r-… of view and print); how guides
/// are drawn follows ECMA-376, this Excel shows none.
/// </summary>
public sealed class TextSteps : SmallSteps
{
    public override string Name => "texts";

    public override void Run(string folder)
    {
        foreach (var steps in new Action[] { Turned, Window, Panels, Pages, Orders, Guides, Followed, Damaged, Drawn, Effects })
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

    static Workbook Saved(Workbook book) => Workbook.Open(book.ToArray());

    static string Part(Workbook book, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(book.ToArray()));
        using var reader = new StreamReader(zip.GetEntry(name)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    /// <summary>The texts of a scene with where they begin, line after line from left to right.</summary>
    static List<(double X, double Y, string Text)> Texts(IEnumerable<SceneItem> items)
    {
        var found = new List<(double X, double Y, string Text)>();
        void Walk(IEnumerable<SceneItem> some)
        {
            foreach (var item in some)
            {
                if (item is TextItem text)
                    found.Add((text.X, text.Y, text.Text));
                else if (item is IHoldsItems held)
                    Walk(held.Items);
            }
        }
        Walk(items);
        return [.. found.OrderBy(t => Math.Round(t.Y)).ThenBy(t => t.X)];
    }

    void Turned()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = "Nord";
        Is("a sheet begins at the left", false, sheet.View.RightToLeft);
        sheet.View = sheet.View with { RightToLeft = true };
        Is("it is turned round", true, sheet.View.RightToLeft);
        Is("the file says so", true, Part(book, "xl/worksheets/sheet1.xml").Contains("rightToLeft=\"1\"", StringComparison.Ordinal));
        using (var again = Saved(book))
            Is("saved and opened", true, again.Sheets[0].View.RightToLeft);
        var copy = book.CopySheet(sheet);
        Is("a copy goes the same way", true, copy.View.RightToLeft);
        Is("a new sheet does not", false, book.AddSheet("New").View.RightToLeft);
        sheet.View = sheet.View with { RightToLeft = false };
        Is("and back", false, Part(book, "xl/worksheets/sheet1.xml").Contains("rightToLeft", StringComparison.Ordinal));
    }

    void Window()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        for (var r = 0; r < 60; r++)
        {
            for (var c = 0; c < 30; c++)
                sheet[r, c] = r * c;
        }
        sheet.SetColumnWidth("B", 20);
        sheet.HideColumns(3, 3);
        sheet.GroupColumns(5, 7);
        sheet.GroupRows(4, 8);
        sheet.FreezePanes(2, 1);
        sheet.AutoFilter("A1:D20");
        sheet.Select("C4:E8");
        var drawing = sheet.AddShape("rect", 420, 180, 75, 40);
        foreach (var zoom in new[] { 100, 130 })
        {
            sheet.View = sheet.View with { RightToLeft = false };
            var left = new SheetWindow(sheet, 900, 500) { Zoom = zoom };
            var ranges = new[] { "A1", "B2", "C4:E8", "F1:H1", "K20", "A1:C3" }.Select(r => RangeRef.Parse(r)).ToList();
            void Scroll(SheetWindow window) => window.ScrollTo(12, 5);
            Scroll(left);
            var places = ranges.Select(left.Bounds).ToList();
            var shape = left.Bounds(drawing);
            var hits = new List<(double X, double Y, WindowHit Hit)>();
            for (var y = 3.5; y < 500; y += 11)
            {
                for (var x = 3.5; x < 900; x += 13)
                    hits.Add((x, y, left.HitTest(x, y)));
            }
            sheet.View = sheet.View with { RightToLeft = true };
            var right = new SheetWindow(sheet, 900, 500) { Zoom = zoom };
            Scroll(right);
            var turned = ranges.Select(right.Bounds).ToList();
            Is($"cells lie as far from the right edge at {zoom} percent", "",
                string.Join(" ", ranges.Where((_, k) => places[k] is { } a ? turned[k] is not { } b || Math.Abs(900 - b.Right - a.X) > 1e-6 || b.Width != a.Width || b.Y != a.Y : turned[k] != null)));
            // Objects begin a pixel left of their places whichever way the columns run (measured).
            Is($"an object lies as far from the right edge at {zoom} percent", shape is { } s ? new WindowRect(898 - s.Right, s.Y, s.Width, s.Height) : null, right.Bounds(drawing));
            (WindowPart, CellRef, string?, int) Told(WindowHit hit) => (hit.Part, hit.Cell, hit.Drawing?.Name, hit.Level);
            var others = hits.Select(h => (h.X, h.Y, Was: Told(h.Hit), Now: Told(right.HitTest(900 - h.X, h.Y)))).Where(h => h.Now != h.Was).ToList();
            // At an edge a pixel is one line's or the next's: a few of three thousand places.
            Is($"what lies at a place at {zoom} percent", "", others.Count <= 12 ? "" : string.Join("; ", others.Take(8).Select(h => $"{h.X},{h.Y} {h.Was} {h.Now}")));
            Is($"the parts there are at {zoom} percent", 12, hits.Select(h => h.Hit.Part).Distinct().Count());
        }
        var window = new SheetWindow(sheet, 900, 500);
        var before = window.FirstColumn;
        window.ScrollBy(-200, 0);
        Is("the later columns come from the left", true, window.FirstColumn > before || window.OffsetX > 0);
        window.ScrollIntoView(RangeRef.Parse("AC50"));
        Is("a cell scrolled to is seen", true, window.Bounds(RangeRef.Parse("AC50")) is { } seen && seen.X >= 0 && seen.Right <= 900 && seen.Bottom <= 500);
        Is("the arrow keys' jumps stay those of the cells", "AD1", sheet.Jump("A1", Direction.Right).ToString());
        window.ScrollTo(12, 5);
        sheet.Enter(20, 9, "=1/0");
        book.Recalculate();
        var failed = window.Bounds(RangeRef.Parse("J21"))!.Value;
        Is("a failed check has its corner at the right", WindowPart.ErrorMark, window.HitTest(failed.Right - 1.5, failed.Y + 1).Part);
        Is("and none at the left", WindowPart.Cell, window.HitTest(failed.X + 1.5, failed.Y + 1).Part);
    }

    /// <summary>Slicers and timelines are turned round with the columns, and what the mouse does on them.</summary>
    void Panels()
    {
        using var book = Workbook.Create("Data", "Out");
        var (data, sheet) = (book.Sheets[0], book.Sheets[1]);
        (data[0, 0], data[0, 1]) = ("Region", "Date");
        for (var r = 1; r <= 12; r++)
            (data[r, 0], data[r, 1]) = ($"R{r % 7}", 45000 + 20 * r);
        data.Format("B2:B13", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        var table = data.AddTable("A1:B13", "Sales");
        var slicer = sheet.AddSlicer(table, "Region", 60, 30);
        slicer.Columns = 2;
        (int, string?) Told(WindowHit hit) => ((int)hit.Part, hit.Item?.Caption);
        var left = new SheetWindow(sheet, 900, 500);
        var hits = new List<(double X, double Y, (int, string?) Told)>();
        for (var y = 25.5; y < 400; y += 7)
        {
            for (var x = 30.5; x < 890; x += 3)
                hits.Add((x, y, Told(left.HitTest(x, y))));
        }
        sheet.View = sheet.View with { RightToLeft = true };
        var right = new SheetWindow(sheet, 900, 500);
        var others = hits.Where(h => h.Told != Told(right.HitTest(898 - h.X, h.Y))).ToList();
        Is("the parts of a slicer lie as far from the right edge", "", others.Count <= 12 ? "" : string.Join("; ", others.Take(8).Select(h => $"{h.X},{h.Y} {h.Told}")));
        Is("its items are all there", 7, hits.Select(h => h.Told.Item2).OfType<string>().Distinct().Count());
        var first = hits.First(h => h.Told.Item2 == slicer.Items[0].Caption);
        Is("a click chooses the item there", true, right.Click(898 - first.X, first.Y));
        Is("the item chosen", slicer.Items[0].Caption, string.Join(" ", slicer.Items.Where(i => i.Chosen).Select(i => i.Caption)));
        right.Pointer = (898 - first.X, first.Y);
        Is("the mouse over it", true, right.PointerShows);
        // Texts end where they begin else: the items of the first column stand right of those of the second one.
        var texts = Texts(right.Paint().Items).Where(t => slicer.Items.Any(i => i.Caption == t.Text)).ToDictionary(t => t.Text, t => t.X);
        Is("the first item right of the second", true, texts[slicer.Items[0].Caption] > texts[slicer.Items[1].Caption]);
    }

    void Pages()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        for (var c = 0; c < 24; c++)
        {
            sheet[0, c] = $"C{c}";
            sheet[30, c] = $"D{c}";
        }
        var left = book.Pages().Select(p => Texts(p.Items)).ToList();
        sheet.View = sheet.View with { RightToLeft = true };
        var right = book.Pages().Select(p => Texts(p.Items)).ToList();
        Is("as many pages", left.Count, right.Count);
        Is("in the same order", true, left.Zip(right).All(p => p.First.Select(t => t.Text).Order().SequenceEqual(p.Second.Select(t => t.Text).Order())));
        Is("their columns from the right", string.Join(" ", left[0].Where(t => t.Text[0] == 'C').Select(t => t.Text).Reverse()),
            string.Join(" ", right[0].Where(t => t.Text[0] == 'C').Select(t => t.Text)));
    }

    void Orders()
    {
        const string shalom = "\u05E9\u05DC\u05D5\u05DD";
        string Shown(string text, int order, bool wraps = false)
        {
            using var book = Workbook.Create();
            var sheet = book.Sheets[0];
            sheet.SetColumnWidth("A", 30);
            sheet.View = sheet.View with { Headings = false };
            sheet["A1"] = text;
            sheet.Format("A1", new FormatChange { ReadingOrder = order, WrapText = wraps });
            using var again = Saved(book);
            Is($"the reading order of \"{text}\" is kept", order, again.Sheets[0].Style(0, 0).Alignment.ReadingOrder);
            var window = new SheetWindow(sheet, 600, 200) { ShowSelection = false };
            return string.Concat(Texts(window.Paint().Items).Select(t => t.Text));
        }
        string Sorted(string text) => string.Concat(text.Where(c => c != ' '));
        Is("a text begins on the side of its first letter", "Nord" + shalom, Sorted(Shown(shalom + " Nord", 0)));
        Is("or on the left, if it is told to", shalom + "Nord", Sorted(Shown(shalom + " Nord", 1)));
        Is("a number stands left of the letters before it", "12" + shalom, Sorted(Shown(shalom + " 12", 1)));
        Is("a Latin text from right to left has its stop at the left", ".Nord", Sorted(Shown("Nord.", 2)));
        Is("by its context it does not", "Nord.", Sorted(Shown("Nord.", 0)));
        Is("lines of a cell that wraps go one way", ".Nord.Ost", Sorted(Shown("Nord.\nOst.", 2, true)));
    }

    static PhoneticGuide Tokyo => new([new(0, 2, "\u30C8\u30A6\u30AD\u30E7\u30A6"), new(2, 1, "\u30C8")]);
    const string City = "\u6771\u4EAC\u90FD";

    void Guides()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = City;
        sheet["B1"] = 5;
        sheet["C1"] = City;
        Is("a text has no guides by itself", null, sheet.Phonetic("A1"));
        Refused<InvalidOperationException>("a number has none", () => sheet.SetPhonetic("B1", Tokyo));
        Refused<ArgumentException>("a guide beside the text", () => sheet.SetPhonetic("A1", new([new(2, 5, "a")])));
        book.History.Begin("guides");
        sheet.SetPhonetic("A1", Tokyo with { Alignment = PhoneticAlignment.Center, Characters = PhoneticCharacters.Hiragana });
        Is("they are read as they were set", "\u30C8\u30A6\u30AD\u30E7\u30A6\u30C8", sheet.Phonetic("A1")!.Text);
        Is("another cell of the same text has none", null, sheet.Phonetic("C1"));
        Is("they are not shown", false, sheet.ShowsPhonetic("A1"));
        book.History.Begin("show");
        sheet.ShowPhonetic("A1");
        Is("they are shown", true, sheet.ShowsPhonetic("A1"));
        using (var again = Saved(book))
        {
            var other = again.Sheets[0];
            Is("saved and opened", true, other.Phonetic("A1") is { } guide && guide.Runs.SequenceEqual(Tokyo.Runs) && guide.Alignment == PhoneticAlignment.Center && guide.Characters == PhoneticCharacters.Hiragana);
            Is("shown as before", true, other.ShowsPhonetic("A1"));
            Is("the text itself", City, other["A1"].Text);
        }
        book.History.Undo();
        Is("undone: no longer shown", (false, true), (sheet.ShowsPhonetic("A1"), sheet.Phonetic("A1") != null));
        book.History.Undo();
        Is("undone: no guides", null, sheet.Phonetic("A1"));
        book.History.Redo();
        book.History.Redo();
        Is("done again", (true, true), (sheet.ShowsPhonetic("A1"), sheet.Phonetic("A1") != null));
        sheet.SetPhonetic("A1", null);
        Is("taken away", (null, City), (sheet.Phonetic("A1"), sheet["A1"].Text));
        sheet.ShowPhonetic("B:B");
        sheet.ShowPhonetic("4:4");
        Is("columns and rows show them too", (true, true, false), (sheet.ShowsPhonetic("B7"), sheet.ShowsPhonetic("F4"), sheet.ShowsPhonetic("F7")));
        using (var again = Saved(book))
            Is("saved and opened as well", (true, true, false), (again.Sheets[0].ShowsPhonetic("B7"), again.Sheets[0].ShowsPhonetic("F4"), again.Sheets[0].ShowsPhonetic("F7")));
        sheet.ShowPhonetic("B:B", false);
        Is("a column no longer", false, sheet.ShowsPhonetic("B7"));
    }

    void Followed()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        void Fresh()
        {
            sheet.ClearCells("A1:H20");
            sheet["A1"] = "b";
            sheet["A2"] = City;
            sheet["A3"] = "a";
            sheet.SetPhonetic("A2", Tokyo);
            sheet.ShowPhonetic("A2");
        }
        bool Has(string cell) => sheet.Phonetic(cell)?.Text == Tokyo.Text && sheet.ShowsPhonetic(cell);
        Fresh();
        sheet.InsertRows(0, 2);
        sheet.InsertColumns(0);
        Is("rows and columns inserted", true, Has("B4"));
        sheet.DeleteRows(0, 2);
        sheet.DeleteColumns(0);
        Is("and deleted", true, Has("A2"));
        sheet.CopyCells("A2", "C5:C6");
        Is("copied", (true, true, true), (Has("C5"), Has("C6"), Has("A2")));
        sheet.MoveCells("A2", "E9");
        Is("moved", (true, false), (Has("E9"), sheet.Phonetic("A2") != null));
        Fresh();
        sheet.Sort("A1:A3", new SortField(0, descending: true));
        Is("sorted", true, Enumerable.Range(1, 3).Any(r => Has($"A{r}") && sheet[$"A{r}"].Text == City));
        Fresh();
        Is("a copied sheet", true, book.CopySheet(sheet) is var copy && copy.Phonetic("A2")?.Text == Tokyo.Text && copy.ShowsPhonetic("A2"));
        sheet.Format("A2", new FormatChange { Bold = true });
        Is("formatted", true, Has("A2"));
        sheet["A2"] = City;
        Is("a new entry has none", null, sheet.Phonetic("A2"));
        Fresh();
        sheet.ClearCells("A2", CellClear.Contents);
        Is("cleared", null, sheet.Phonetic("A2"));
    }

    void Damaged()
    {
        using var book = Workbook.Create();
        book.Sheets[0]["A1"] = City;
        byte[] With(string inner)
        {
            var stream = new MemoryStream();
            stream.Write(book.ToArray());
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
            {
                var entry = zip.GetEntry("xl/sharedStrings.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                    xml = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(zip.CreateEntry("xl/sharedStrings.xml").Open(), new UTF8Encoding(false));
                writer.Write(xml.Replace("</t></si>", "</t>" + inner + "</si>", StringComparison.Ordinal));
            }
            return stream.ToArray();
        }
        foreach (var (what, inner) in new[]
        {
            ("a guide that ends before it begins", "<rPh sb=\"2\" eb=\"1\"><t>a</t></rPh>"),
            ("a guide beside the text", "<rPh sb=\"0\" eb=\"900000\"><t>a</t></rPh>"),
            ("a guide of no place", "<rPh><t>a</t></rPh>"),
            ("a guide of other numbers", "<rPh sb=\"-1\" eb=\"x\"><t>a</t></rPh>"),
            ("a font that is not there", "<rPh sb=\"0\" eb=\"1\"><t>a</t></rPh><phoneticPr fontId=\"999\" type=\"none\" alignment=\"up\"/>"),
        })
        {
            using var again = Workbook.Open(With(inner));
            var sheet = again.Sheets[0];
            sheet.ShowPhonetic("A1");
            again.DrawsPhonetics = true;
            Is(what, City, sheet["A1"].Text);
            Is(what + ", read", true, sheet.Phonetic("A1")?.Runs.All(r => r.Start >= 0 && r.Length >= 0 && r.Start + r.Length <= City.Length) ?? true);
            Is(what + ", drawn", true, new SheetWindow(sheet, 300, 200).Paint().Items.Count > 0);
            Is(what + ", saved", City, Saved(again).Sheets[0]["A1"].Text);
        }
    }

    void Drawn()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = City;
        sheet.SetPhonetic("A1", Tokyo);
        var plain = sheet.RowHeight(0);
        sheet.ShowPhonetic("A1");
        List<(double X, double Y, string Text)> Now() => Texts(new SheetWindow(sheet, 400, 200).Paint().Items);
        Is("a workbook draws no guides unless told to", (false, plain, false), (book.DrawsPhonetics, sheet.RowHeight(0), Now().Any(t => t.Text.Contains('\u30C8'))));
        book.DrawsPhonetics = true;
        Is("told to, the row is higher", true, sheet.RowHeight(0) > plain);
        var drawn = Now();
        var guide = drawn.FirstOrDefault(t => t.Text.Contains('\u30C8'));
        var text = drawn.FirstOrDefault(t => t.Text.Contains('\u6771'));
        Is("the guides stand over the text", true, guide.Text != null && text.Text != null && guide.Y < text.Y);
        Is("the text over their row's foot", true, text.Y < 20 * 0.75 + sheet.RowHeight(0));
        Is("on pages too", true, book.Pages().SelectMany(p => Texts(p.Items)).Any(t => t.Text.Contains('\u30C8')));
        sheet.ShowPhonetic("A1", false);
        Is("hidden, the row is as it was", plain, sheet.RowHeight(0));
    }

    void Effects()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = "Nord";
        var before = sheet.Style(0, 0).Font;
        Is("a font has no effects", (false, false, false, false), (before.Outline, before.Shadow, before.Condense, before.Extend));
        sheet.Format("A1", new FormatChange { FontOutline = true, FontShadow = true });
        using (var again = Saved(book))
            Is("saved and opened", (true, true, false, false), again.Sheets[0].Style(0, 0).Font is var f ? (f.Outline, f.Shadow, f.Condense, f.Extend) : default);
        var picture = Texts(new SheetWindow(sheet, 300, 100).Paint().Items);
        book.History.Begin("effects");
        sheet.Format("A1", new FormatChange { FontOutline = false, FontShadow = false });
        Is("they are not drawn, as in Excel", true, picture.SequenceEqual(Texts(new SheetWindow(sheet, 300, 100).Paint().Items)));
        Is("taken away", (false, false), (sheet.Style(0, 0).Font.Outline, sheet.Style(0, 0).Font.Shadow));
        book.History.Undo();
        Is("undone", (true, true), (sheet.Style(0, 0).Font.Outline, sheet.Style(0, 0).Font.Shadow));
        sheet.SetTextRuns("A1", [new RichTextRun("No", new CellFont { Name = "Calibri", Size = 11, Outline = true }), new RichTextRun("rd", new CellFont { Name = "Calibri", Size = 11, Shadow = true })]);
        using (var again = Saved(book))
            Is("of parts of a text", "outline shadow", string.Join(" ", again.Sheets[0].TextRuns("A1").Select(r => r.Font!.Outline ? "outline" : r.Font.Shadow ? "shadow" : "none")));
    }
}
