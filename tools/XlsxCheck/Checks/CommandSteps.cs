using System.Diagnostics;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// The steps of `small` about the commands that work something out from the cells: Flash Fill, what a filter's menu shows, the arrows of the
/// auditing toolbar, names put into formulas, texts broken over rows.
/// </summary>
sealed partial class CommandSteps : SmallSteps
{
    public override string Name => "commands";

    public override void Run(string folder)
    {
        FlashFill(folder);
        FilterMenus();
        Arrows();
        Circles();
        ApplyNames();
        Justify();
        MergedCells();
        Groups();
    }

    /// <summary>A sheet of texts and numbers, row by row; a formula begins with =.</summary>
    static Workbook Of(params object?[][] rows)
    {
        var book = Workbook.Create("Data");
        book.Clock = () => new DateTime(2026, 12, 24, 9, 0, 0);
        var sheet = book.Sheets[0];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < rows[r].Length; c++)
            {
                switch (rows[r][c])
                {
                    case string formula when formula.StartsWith('='):
                        sheet.SetFormula(r, c, formula);
                        break;
                    case string text:
                        sheet.SetValue(r, c, text);
                        break;
                    case bool logical:
                        sheet.SetValue(r, c, logical);
                        break;
                    case int or double:
                        sheet.SetValue(r, c, Convert.ToDouble(rows[r][c]));
                        break;
                }
            }
        }
        book.Calculate();
        book.History.Clear();
        return book;
    }

    static string Column(Worksheet sheet, int column, int rows) => string.Join("|", Enumerable.Range(0, rows).Select(r => sheet.EntryText(r, column)));

    /// <summary>What a macro gives back, or the error it ends with.</summary>
    static string Macro(Workbook book, string code)
    {
        var macros = book.Macros ?? book.AddMacros();
        var module = macros["Commands"] ?? macros.Add(VbaModuleKind.Standard, "Commands");
        module.Code = "Function Test()\nOn Error GoTo Failed\n" + code + "\nExit Function\nFailed:\nTest = \"error \" & Err.Number\nEnd Function";
        return macros.Run("Commands.Test").ToText();
    }

    void FlashFill(string folder)
    {
        object?[][] names = [["Name", "First", "Short"], ["John Smith", "John", "J. Smith"], ["Ann Miller", null, null], ["Peter Lee", null, null], ["Mary Jones", null, null]];
        using var book = Of(names);
        var sheet = book.Sheets[0];
        Is("nothing changes to look at what would be filled", "B3 Ann, B4 Peter, B5 Mary", string.Join(", ", sheet.FlashFillPreview("B3").Select(e => $"{e.Cell} {e.Text}")));
        Is("a preview is no step", 0, book.History.Steps.Count);
        book.History.Begin("Flash Fill");
        Is("filled", true, sheet.FlashFill("B3"));
        Is("the column", "First|John|Ann|Peter|Mary", Column(sheet, 1, 5));
        book.History.Begin("Flash Fill");
        Is("a second column", true, sheet.FlashFill("C1:C5"));
        Is("its texts", "Short|J. Smith|A. Miller|P. Lee|M. Jones", Column(sheet, 2, 5));
        book.History.Begin("Nothing");
        Is("nothing is left", false, sheet.FlashFill("C1:C5"));
        Is("two steps", 2, book.History.Steps.Count);
        book.History.Undo();
        Is("one taken back", "Short|J. Smith|||", Column(sheet, 2, 5));
        book.History.Undo();
        Is("both taken back", "First|John|||", Column(sheet, 1, 5));
        book.History.Redo();
        Is("done again", "First|John|Ann|Peter|Mary", Column(sheet, 1, 5));
        using (var again = Workbook.Open(book.ToArray()))
            Is("saved", "First|John|Ann|Peter|Mary", Column(again.Sheets[0], 1, 5));

        // What is refused leaves everything as it is.
        using var other = Of(names);
        sheet = other.Sheets[0];
        Refused<InvalidOperationException>("two columns at once", () => sheet.FlashFill("B1:C5"));
        sheet.Protect();
        Refused<InvalidOperationException>("a protected sheet", () => sheet.FlashFill("B2:B5"));
        sheet.Unprotect();
        using var strange = Of(["John Smith", "John"], ["Ann Miller", "Miller"], ["Peter Lee"]);
        Is("examples no rule explains together", false, strange.Sheets[0].FlashFill("B1:B3"));
        Is("nothing was done", 0, strange.History.Steps.Count);

        // A macro of the same, and its error.
        using var macros = Of(names);
        Is("in a macro", "Ann Peter Mary", Macro(macros, "Range(\"B2:B5\").FlashFill\nTest = Range(\"B3\") & \" \" & Range(\"B4\") & \" \" & Range(\"B5\")"));
        Is("nothing left in a macro", "error 1004", Macro(macros, "Range(\"B2:B5\").FlashFill"));
        Is("two columns in a macro", "error 1004", Macro(macros, "Range(\"B2:C5\").FlashFill"));

        // Long tables: the rule is looked for once.
        using var large = Workbook.Create("Data");
        sheet = large.Sheets[0];
        for (var r = 0; r < 100_000; r++)
            sheet.SetValue(r, 0, $"Name{r % 977} Second{r % 1009}");
        sheet.SetValue(0, 1, "N. Second0");
        var clock = Stopwatch.StartNew();
        Is("100,000 rows", true, sheet.FlashFill("B1"));
        Is("the last of them", $"N. Second{99_999 % 1009}", sheet[99_999, 1].Text);
        Is("in less than three seconds", true, clock.Elapsed.TotalSeconds < 3);
        // Texts with many places alike do not take long, either.
        var words = string.Join(' ', Enumerable.Range(0, 40).Select(i => (char)('a' + i % 5)));
        using var alike = Of([words, "a b c d e a"], [words + " f", null], ["b " + words, null]);
        clock.Restart();
        alike.Sheets[0].FlashFill("B1:B3");
        Is("many ways to say the same", true, clock.Elapsed.TotalSeconds < 1);
    }

    static string Said(IEnumerable<FilterChoice> lines) => string.Join(", ", lines.Select(l =>
        (l.IsShown switch { true => "", false => "-", _ => "~" }) + l.Text + (l.Count > 1 ? "*" + l.Count : "") + (l.Parts.Count > 0 ? "(" + Said(l.Parts) + ")" : "")));

    void FilterMenus()
    {
        using var book = Of(["Fruit", "Town", "Price"], ["pear", "Ulm", 2.5], ["Apple", "Bonn", 2.504], ["apple ", "Ulm", 12], [null, "Kiel", true], ["  ", "Ulm", "=1/0"], ["fig", "bonn", "n/a"], [7, null, -1]);
        var sheet = book.Sheets[0];
        Refused<InvalidOperationException>("a menu without a filter", () => sheet.FilterChoices(1));
        sheet.Format("C2:C8", new FormatChange { NumberFormat = "0.00" });
        sheet.AutoFilter("A1:C8");
        Is("values that look alike are one, the blanks last", "7, Apple*2, fig, pear, (Blanks)*2", Said(sheet.FilterChoices(1).Values));
        Is("numbers in their format, then texts, logical values, errors", "-1.00, 2.50*2, 12.00, n/a, TRUE, #DIV/0!", Said(sheet.FilterChoices(3).Values));
        Is("the commands of most values", (FilterMenu.Text, FilterMenu.Number), (sheet.FilterChoices(1).Menu, sheet.FilterChoices(3).Menu));
        Refused<ArgumentOutOfRangeException>("a column beyond", () => sheet.FilterChoices(4));

        // What the columns' filters keep, one upon the other.
        sheet.AutoFilter("A1:C8", 2, ColumnFilter.Equal("Ulm"));
        Is("the rows of another column's filter", "apple, pear, (Blanks)", Said(sheet.FilterChoices(1).Values));
        Is("one's own filter hides nothing from its list", "-Bonn*2, -Kiel, Ulm*3, -(Blanks)", Said(sheet.FilterChoices(2).Values));
        var menu = sheet.FilterChoices(2);
        sheet.AutoFilter("A1:C8", 2, FilterChoices.Keep(menu.Values.Where(l => l.Text is "Kiel" or "(Blanks)")));
        Is("two lines ticked", "-Bonn*2, Kiel, -Ulm*3, (Blanks)", Said(sheet.FilterChoices(2).Values));
        Is("the rows shown", "5 8", string.Join(' ', Enumerable.Range(1, 7).Where(r => !sheet.IsRowHidden(r)).Select(r => r + 1)));
        Refused<ArgumentException>("no line ticked", () => FilterChoices.Keep([]));
        sheet.ShowAllData();
        sheet.HideRows(1, 1);
        Is("a row hidden by hand", "7, Apple*2, fig, pear, (Blanks)*2", Said(sheet.FilterChoices(1).Values));

        // Dates.
        using var dates = Of(["Day", "Time"], [45000, 45000.25], [45366, 45000.5], [45001, 45000.500_694_444_444_4], [44000, 0.75], [45366, 45000.500_706_018_518_5], [null, "x"]);
        sheet = dates.Sheets[0];
        sheet.Format("A2:A9", new FormatChange { NumberFormat = "m/d/yyyy" });
        sheet.Format("B2:B9", new FormatChange { NumberFormat = "m/d/yyyy h:mm" });
        sheet.AutoFilter("A1:B9");
        Is("dates as a tree, the latest year first", "2024*2(March*2(15*2)), 2023*2(March*2(15, 16)), 2020(June(18)), (Blanks)*3", Said(sheet.FilterChoices(1).Values));
        Is("the commands for dates", FilterMenu.Date, sheet.FilterChoices(1).Menu);
        Is("times below their day", "2023*4(March*4(15*4(06, 12*3(:00, :01*2(:00, :01))))), 1/0/1900 18:00, x, (Blanks)*2", Said(sheet.FilterChoices(2).Values));
        var month = sheet.FilterChoices(1).Values[1].Parts[0];
        sheet.AutoFilter("A1:B9", 1, FilterChoices.Keep([month.Parts[0], sheet.FilterChoices(1).Values[2]]));
        Is("a day and a year ticked", "-2024*2(-March*2(-15*2)), ~2023*2(~March*2(15, -16)), 2020(June(18)), -(Blanks)*3", Said(sheet.FilterChoices(1).Values));
        Is("the rows of them", "2 5", string.Join(' ', Enumerable.Range(1, 6).Where(r => !sheet.IsRowHidden(r)).Select(r => r + 1)));
        dates.GroupsFilterDates = false;
        Is("dates as values", "-(Blanks)*3", Said(sheet.FilterChoices(1).Values.TakeLast(1)));
        Is("in their order", "6/18/2020, 3/15/2023, -3/16/2023, -3/15/2024*2, -(Blanks)*3", Said(sheet.FilterChoices(1).Values));
        using (var again = Workbook.Open(dates.ToArray()))
            Is("the option is saved", false, again.GroupsFilterDates);
        dates.GroupsFilterDates = true;
        dates.Culture = Culture.DeDE;
        Is("in German", "2024*2(M\u00E4rz*2(15*2)), (Leere)*3", Said(new[] { sheet.FilterChoices(1).Values[0], sheet.FilterChoices(1).Values[^1] }).Replace("-", ""));

        // Colors and icons.
        using var looks = Of(["A", "B"], [1, 1], [2, 2], [3, 3], [4, 4]);
        sheet = looks.Sheets[0];
        sheet.AutoFilter("A1:B5");
        var plain = sheet.FilterChoices(1);
        Is("no colors", (0, 0, 0), (plain.CellColors.Count, plain.FontColors.Count, plain.Icons.Count));
        sheet.Format("A3", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) });
        sheet.Format("A4", new FormatChange { FontColor = StyleColor.FromRgb(0xFF0000) });
        sheet.AddConditionalFormat("B2:B5", ConditionalRule.IconSet("3Arrows"));
        plain = sheet.FilterChoices(1);
        Is("the colors that occur", "none FFFF00|automatic FF0000", string.Join(' ', plain.CellColors.Select(c => c?.ToString("X6") ?? "none")) + "|" + string.Join(' ', plain.FontColors.Select(c => c?.ToString("X6") ?? "automatic")));
        Is("the icons", "3Arrows 1, 3Arrows 2, 3Arrows 3", string.Join(", ", sheet.FilterChoices(2).Icons.Select(i => $"{i!.Value.Set} {i.Value.Icon}")));

        // A table's menu, and a long list.
        using var large = Workbook.Create("Data");
        sheet = large.Sheets[0];
        sheet.SetValue(0, 0, "Key");
        for (var r = 1; r <= 60_000; r++)
            sheet.SetValue(r, 0, "Key " + r % 20_000);
        var table = sheet.AddTable("A1:A60001");
        var clock = Stopwatch.StartNew();
        var long_ = table.FilterChoices("Key");
        Is("10,000 values at most", (10_000, false), (long_.Values.Count, long_.IsComplete));
        Is("in less than two seconds", true, clock.Elapsed.TotalSeconds < 2);
        table.RemoveAutoFilter();
        Refused<InvalidOperationException>("a table without a filter", () => table.FilterChoices(1));
    }

    /// <summary>The arrows of a sheet in the order they were drawn, those from errors with an exclamation mark.</summary>
    static string Said(IReadOnlyList<TraceArrow> arrows)
    {
        string Place(SheetRange place, TraceArrow arrow) => arrow.Direction == TraceDirection.Cells || place.Sheet.Index == 0 ? place.Range.ToMarkup() : place.ToString();
        return string.Join(" ", arrows.Select(a => string.Join("+", a.From.Select(f => Place(f, a))) + ">" + string.Join("+", a.To.Select(t => Place(t, a))) + (a.IsError ? "!" : "")));
    }

    /// <summary>How many lines of a color the window of a sheet draws.</summary>
    static int Lines(Worksheet sheet, int color)
    {
        static IEnumerable<PathItem> Paths(IEnumerable<SceneItem> items) =>
            items.SelectMany(i => i is PathsItem paths ? paths.Paths : i is IHoldsItems held ? Paths(held.Items) : []);
        return Paths(new SheetWindow(sheet, 500, 300) { ShowSelection = false }.Paint().Items)
            .Count(p => p.Stroke is { } stroke && (int)(stroke.R * 255) << 16 == (color & 0xFF0000) && (int)(stroke.G * 255) << 8 == (color & 0xFF00) && (int)(stroke.B * 255) == (color & 0xFF));
    }

    void Arrows()
    {
        using var book = Of([1, "=A1*2", "=B1+B2", "=C1+C2+C3"], [2, "=A2+B1", "=SUM(B1:B3)+A1+A1"], [3, "=SUM(A1:A3)", "=Other!A1+B3+Other!B2"], [null, null, null], [0, "=1/A5", "=B5+A1", "=C5+B1"]);
        var sheet = book.Sheets[0];
        var other = book.AddSheet("Other");
        other.SetFormula("E5", "=Data!A1*2");
        book.Calculate();
        book.History.Clear();
        Is("no arrows at first", "", Said(sheet.Arrows));
        Is("the first level", true, sheet.ShowPrecedents("D1"));
        Is("the cells D1 reads", "C1>D1 C2>D1 C3>D1", Said(sheet.Arrows));
        Is("the second level", true, sheet.ShowPrecedents("D1"));
        Is("those that these read, elsewhere last", "C1>D1 C2>D1 C3>D1 B1>C1 B2>C1 B1:B3>C2 A1>C2 B3>C3 Other!A1+Other!B2>C3", Said(sheet.Arrows));
        Is("the third", true, sheet.ShowPrecedents("D1"));
        Is("there is no fourth", true, !sheet.ShowPrecedents("D1"));
        Is("the last level goes", true, sheet.ShowPrecedents("D1", remove: true));
        Is("two are left", "C1>D1 C2>D1 C3>D1 B1>C1 B2>C1 B1:B3>C2 A1>C2 B3>C3 Other!A1+Other!B2>C3", Said(sheet.Arrows));
        Is("where an arrow leads", "Other!B2", sheet.NavigateArrow(CellRef.Parse("C3"), true, 1, 2)?.ToString());
        Is("a range from its first cell", "Data!C2", sheet.NavigateArrow(CellRef.Parse("B1"), false, 1)?.ToString());
        Is("a number too high", true, sheet.NavigateArrow(CellRef.Parse("D1"), true, 4) == null);
        Refused<ArgumentOutOfRangeException>("no such link", () => sheet.NavigateArrow(CellRef.Parse("C3"), true, 1, 3));

        sheet.SetValue(0, 0, 5);
        sheet.Format("C1", new FormatChange { Bold = true });
        book.Recalculate();
        Is("values and formats leave them", 9, sheet.Arrows.Count);
        book.History.Begin("a formula");
        sheet.SetFormula("C2", "=B1");
        Is("a formula entered anew takes those into it and into what it read", "C1>D1 C2>D1 C3>D1 B1>C1 B2>C1 B3>C3 Other!A1+Other!B2>C3", Said(sheet.Arrows));
        book.History.Begin("a row elsewhere");
        other.InsertRows(0, 1);
        Is("links follow", "Other!A2+Other!B3", string.Join("+", sheet.Arrows[6].From));
        book.History.Begin("a row");
        sheet.InsertRows(20, 1);
        Is("a row put in takes all", "", Said(sheet.Arrows));
        book.History.Undo();
        book.History.Undo();
        book.History.Undo();
        Is("what is undone brings none back", "", Said(sheet.Arrows));

        sheet.ShowDependents("A1");
        Is("who reads A1: alone, in a range, elsewhere", "A1>B1 A1>C2 A1>C5 A1>B3 A1>Other!E5", Said(sheet.Arrows));
        sheet.ShowDependents("A1");
        Is("the next level", true, sheet.Arrows.Count > 5);
        sheet.ClearArrows();
        Is("all are gone", 0, sheet.Arrows.Count);
        Is("where the error begins", "B5", sheet.ShowErrors("D5").ToString());
        Is("the way back to it", "C5>D5! B5>C5! A5>B5", Said(sheet.Arrows));
        Is("asked again", "D5", sheet.ShowErrors("D5").ToString());
        Is("a cell without", "A1", sheet.ShowErrors("A1").ToString());
        sheet.ShowDependents("A1");

        var steps = book.History.Steps.Count;
        Is("drawn: blue lines and red ones, one dashed", (5, 2, 1), (Lines(sheet, 0x0000FF), Lines(sheet, 0xFF0000), Lines(sheet, 0x000000) > 0 ? 1 : 0));
        using (var again = Workbook.Open(book.ToArray()))
            Is("not saved", 0, again.Sheets[0].Arrows.Count);
        Is("no step", steps, book.History.Steps.Count);
        sheet.Protect();
        Refused<InvalidOperationException>("on a protected sheet", () => sheet.ShowPrecedents("D1"));
        Refused<InvalidOperationException>("taken away there", () => sheet.ClearArrows());
        sheet.Unprotect();
        sheet.ClearArrows();
        Is("nothing drawn without", 0, Lines(sheet, 0x0000FF) + Lines(sheet, 0xFF0000));

        // A chain of formulas, each level once; and many that read one cell.
        using var large = Of([1]);
        var many = large.Sheets[0];
        for (var r = 0; r < 20_000; r++)
            many.SetFormula(r, 2, "=$A$1+ROW()");
        large.Calculate();
        var watch = System.Diagnostics.Stopwatch.StartNew();
        many.ShowDependents("A1");
        Is("no more arrows than anybody can see", 10_000, many.Arrows.Count);
        many.SetFormula("C5", "=1");
        Is("one less", 9_999, many.Arrows.Count);
        _ = Lines(many, 0x0000FF);
        Is($"in time ({watch.ElapsedMilliseconds} ms)", true, watch.ElapsedMilliseconds < 4000);
    }

    void Circles()
    {
        using var book = Of([1, 7, "x"], [9, 3, null], ["=A2*2", "=\"\"", 4]);
        var sheet = book.Sheets[0];
        var rule = new DataValidation { Kind = ValidationKind.Whole, Operator = ComparisonOperator.Between, First = "1", Second = "5" };
        sheet.SetValidation("A1:C4", rule with { IgnoreBlank = true });
        string Circled() => string.Join(" ", sheet.Circles.Select(c => c.ToMarkup()));
        sheet.CircleInvalid();
        Is("what breaks the rule", "B1 C1 A2 A3 B3", Circled());
        sheet.SetValue(0, 1, 2);
        Is("they stay as values change", "B1 C1 A2 A3 B3", Circled());
        sheet.CircleInvalid();
        Is("asked again", "C1 A2 A3 B3", Circled());
        Is("drawn", 4, Lines(sheet, 0xFF0000));
        sheet.SetValidation("A1:C4", rule with { IgnoreBlank = false });
        sheet.CircleInvalid();
        Is("blank cells, too", "C1 A2 C2 A3 B3 A4 B4 C4", Circled());
        sheet.InsertRows(30, 1);
        Is("a row put in takes them away", "", Circled());
        sheet.SetValidation("A1:Z99", rule with { IgnoreBlank = false });
        sheet.CircleInvalid();
        Is("255 at most", 255, sheet.Circles.Count);
        sheet.ClearCircles();
        Is("cleared", 0, sheet.Circles.Count);
    }

    void ApplyNames()
    {
        using var book = Of([null, "Jan", "Feb", "Mar", null, 10], ["North", 1, 2, 3], ["South", 4, 5, 6], ["West", 7, 8, 9], [], [], [], [], [null, null, "=C3*2", "=C3*2", null, null, null, "=F1*2+SUM(B2:C3)+Data!F1"]);
        var sheet = book.Sheets[0];
        foreach (var (name, cells) in new[] { ("Jan", "$B$2:$B$4"), ("Feb", "$C$2:$C$4"), ("Mar", "$D$2:$D$4"), ("North", "$B$2:$D$2"), ("South", "$B$3:$D$3"), ("Price", "$F$1") })
            book.Names.Set(name, "=Data!" + cells);
        book.History.Clear();
        book.History.Begin("names");
        Is("names put in", true, sheet.ApplyNames("A1"));
        Is("a single name, crossings, a sheet stays", "=Price*2+SUM((North Jan):(South Feb))+Data!F1", sheet.EntryText(8, 7));
        Is("the row and the column", "=South Feb*2", sheet.EntryText(8, 3));
        Is("the column's own name left out", "=South*2", sheet.EntryText(8, 2));
        book.Recalculate();
        Is("the same value", 10.0, sheet[8, 3].Number);
        Is("nothing more to replace", false, sheet.ApplyNames("A1"));
        book.History.Undo();
        Is("undone", "=C3*2,=C3*2,=F1*2+SUM(B2:C3)+Data!F1", string.Join(",", new[] { 2, 3, 7 }.Select(c => sheet.EntryText(8, c))));
        book.History.Redo();
        Is("done again", "=South*2", sheet.EntryText(8, 2));
        book.History.Undo();
        Is("some cells, some names", true, sheet.ApplyNames("D9:H9", ["Price"]));
        Is("only that name", "=C3*2,=Price*2+SUM(B2:C3)+Data!F1", string.Join(",", new[] { 3, 7 }.Select(c => sheet.EntryText(8, c))));
        Is("nothing left out", true, sheet.ApplyNames("C9:D9", use: new NameUse { OmitColumn = false, ColumnFirst = true }));
        Is("both names, the column first", "=Feb South*2", sheet.EntryText(8, 2));
        using (var again = Workbook.Open(book.ToArray()))
            Is("saved", "=Feb South*2", again.Sheets[0].EntryText(8, 2));
        sheet.Protect();
        Refused<InvalidOperationException>("on a protected sheet", () => sheet.ApplyNames("A1"));
    }

    void Justify()
    {
        using var book = Of(["The quick brown fox jumps over the lazy dog", 1], ["and runs away"], [], ["", "x"], ["again", "=1+1"]);
        var sheet = book.Sheets[0];
        book.History.Clear();
        book.History.Begin("justify");
        Is("broken anew", true, sheet.Justify("A1:B5", below: true));
        Is("the lines, blank rows between", "The quick brown fox|jumps over the lazy|dog and runs away|||again", Column(sheet, 0, 6));
        Is("the other column stays", "1|||x|=1+1", Column(sheet, 1, 5));
        book.History.Undo();
        Is("undone", "The quick brown fox jumps over the lazy dog|and runs away|||again|", Column(sheet, 0, 6));
        Is("no room", false, sheet.Justify("A1:B1"));
        Is("nothing changed", "The quick brown fox jumps over the lazy dog|and runs away|||again|", Column(sheet, 0, 6));
        Is("room enough", true, sheet.Justify("A1:F5"));
        Is("one line", "The quick brown fox jumps over the lazy dog and runs away|||again|", Column(sheet, 0, 5));
        book.History.Undo();
        sheet.SetFormula(1, 0, "=\"and\"");
        Refused<InvalidOperationException>("a formula", () => sheet.Justify("A1:B5", below: true));
        sheet.SetValue(1, 0, 7.0);
        Refused<InvalidOperationException>("a number", () => sheet.Justify("A1:B5", below: true));
        sheet.SetValue(1, 0, "and");
        sheet.Protect();
        Refused<InvalidOperationException>("on a protected sheet", () => sheet.Justify("A1:B5", below: true));
    }

    /// <summary>Rows and columns put in beside groups and between hidden lines are in the outline where the line is they take their formats from, and never hidden (measured with Excel).</summary>
    void Groups()
    {
        const string within = "1h 1h 1 1h 1h 1h";
        foreach (var rows in new[] { true, false })
        {
            foreach (var (at, format, wanted) in new[] { (3, InsertFormat.Before, "0 1h 1h 1h 1h 1h"), (5, InsertFormat.Before, within), (8, InsertFormat.Before, "1h 1h 1h 1h 1h 1"), (3, InsertFormat.After, "1 1h 1h 1h 1h 1h"),
                (5, InsertFormat.After, within), (8, InsertFormat.After, "1h 1h 1h 1h 1h 0") })
            {
                using var book = Workbook.Create("Data");
                var sheet = book.Sheets[0];
                for (var i = 0; i < 12; i++)
                    sheet.SetValue(rows ? i : 0, rows ? 0 : i, i);
                if (rows)
                {
                    sheet.GroupRows(3, 7);
                    sheet.HideRows(3, 7);
                    sheet.InsertRows(at, 1, format);
                }
                else
                {
                    sheet.GroupColumns(3, 7);
                    sheet.HideColumns(3, 7);
                    sheet.InsertColumns(at, 1, format);
                }
                Is($"{(rows ? "a row" : "a column")} put in at {at} with the formats of the line {(format == InsertFormat.After ? "behind" : "before")}", wanted,
                    string.Join(' ', Enumerable.Range(3, 6).Select(i => (rows ? sheet.RowOutlineLevel(i) : sheet.ColumnOutlineLevel(i)) + ((rows ? sheet.IsRowHidden(i) : sheet.IsColumnHidden(i)) ? "h" : ""))));
            }
        }
    }

    /// <summary>Which merged cells a cell is one of, found by the sheet's lookup as by going through all of them.</summary>
    void MergedCells()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        foreach (var range in (string[])["A1:B2", "C1:F1", "C2:C40", "D3:E4", "G1:H2000", "D5:D6", "E5:F5", "A3:B3", "A1500:B1530", "XFC1:XFD1", "A1048570:B1048576"])
            sheet.Merge(RangeRef.Parse(range));
        Same("merged");
        sheet.InsertRows(2, 3);
        Same("after rows were put in");
        sheet.Unmerge("G1");
        Same("after some were taken apart");
        book.History.Undo();
        Same("undone");

        void Same(string what)
        {
            var wrong = 0;
            foreach (var r in Enumerable.Range(0, 50).Concat([1499, 1500, 1520, 1532, 1533, 1534, 1999, 2000, 2003, 1048566, 1048569, 1048572, 1048575]))
            {
                foreach (var c in Enumerable.Range(0, 10).Concat([16381, 16382, 16383]))
                    wrong += sheet.MergedRange(r, c) == sheet.MergedRanges.Where(m => m.Contains(r, c)).Select(m => (RangeRef?)m).FirstOrDefault() ? 0 : 1;
            }
            Is("merged cells " + what, 0, wrong);
        }
    }
}
