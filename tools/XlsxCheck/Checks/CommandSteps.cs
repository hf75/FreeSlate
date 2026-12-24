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
}
