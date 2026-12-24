using System.Diagnostics;
using FreeSlate;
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
}
