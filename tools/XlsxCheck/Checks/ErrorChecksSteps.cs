using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What a program does with the error checks: asks which a cell fails, goes from one fault to the next, ignores some,
/// turns checks off, undoes, saves; and what a window tells of the green corners. Which cells fail what is measured
/// (`XlsxCheck errorchecks`), and so is what ignoring does to the file (script 23 of `made`); the order in which
/// Excel's dialog goes from fault to fault can be asked of no program and is taken as row by row.
/// </summary>
sealed class ErrorChecksSteps : SmallSteps
{
    public override string Name => "errors";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        book.Clock = () => new DateTime(2026, 12, 23, 12, 0, 0);
        var sheet = book.Sheets[0];
        for (var r = 1; r < 9; r++)
            sheet.SetValue(r, 2, r);
        sheet.Enter(0, 0, "=1/0");
        sheet.Enter(2, 4, "'5");
        sheet.Enter(2, 6, "=SUMME(C2:C5)");
        sheet.Enter(4, 0, "'1.1.31");
        sheet.Enter(6, 1, "=Z99");
        book.Recalculate();

        Is("a formula in error", ErrorCheck.EvaluatesToError, sheet.ErrorChecks("A1"));
        Is("a number as a text", ErrorCheck.NumberAsText, sheet.ErrorChecks("E3"));
        Is("a sum that leaves numbers out", ErrorCheck.OmittedCells, sheet.ErrorChecks("G3"));
        Is("a year of two digits", ErrorCheck.TextDate, sheet.ErrorChecks("A5"));
        Is("a reference to an empty cell", ErrorCheck.EmptyReference, sheet.ErrorChecks("B7"));
        Is("a number", ErrorCheck.None, sheet.ErrorChecks("C3"));
        Is("a cell that is not there", ErrorCheck.None, sheet.ErrorChecks("Z50"));
        Is("references to empty cells are not marked", ErrorCheck.None, sheet.ErrorMarks("B7"));

        string Faults() => string.Join(' ', sheet.ErrorMarks(new RangeRef(0, 0, 99, 25)).Select(f => f.Cell.ToString()));
        Is("all marks, row by row", "A1 E3 G3 A5", Faults());
        Is("the first", "A1", sheet.NextError()?.ToString());
        Is("the next", "E3", sheet.NextError(CellRef.Parse("A1"))?.ToString());
        Is("the next in the row", "G3", sheet.NextError(CellRef.Parse("E3"))?.ToString());
        Is("from a cell without", "A5", sheet.NextError(CellRef.Parse("H3"))?.ToString());
        Is("behind the last", null, sheet.NextError(CellRef.Parse("A5"))?.ToString());
        Is("the last", "A5", sheet.NextError(back: true)?.ToString());
        Is("the one before", "E3", sheet.NextError(CellRef.Parse("G3"), back: true)?.ToString());
        Is("before the first", null, sheet.NextError(CellRef.Parse("A1"), back: true)?.ToString());

        book.ErrorChecks = ErrorCheck.All;
        Is("all checks on", "A1 E3 G3 A5 B7", Faults());
        book.ErrorChecks = ErrorCheck.NumberAsText;
        Is("one check on", "E3", Faults());
        Is("a check that is off is failed all the same", ErrorCheck.EvaluatesToError, sheet.ErrorChecks("A1"));
        book.ErrorChecks = ErrorCheck.Usual;

        book.History.Begin("Ignore Error");
        sheet.IgnoreErrors("E3:G3", ErrorCheck.NumberAsText);
        Is("ignored", "A1 G3 A5", Faults());
        Is("ignored for a cell without a fault too", ErrorCheck.NumberAsText, sheet.IgnoredErrors("F3"));
        Is("ignored and failed", ErrorCheck.NumberAsText, sheet.ErrorChecks("E3"));
        book.History.Undo();
        Is("undone", "A1 E3 G3 A5", Faults());
        book.History.Redo();
        Is("done again", "A1 G3 A5", Faults());
        sheet.IgnoreErrors("A1:Z99", ErrorCheck.All);
        Is("all ignored", "", Faults());
        sheet.IgnoreErrors("A1:Z99", ErrorCheck.All, ignore: false);
        Is("none ignored", "A1 E3 G3 A5", Faults());
        sheet.IgnoreErrors("A1", ErrorCheck.EvaluatesToError);
        sheet.Enter(0, 0, "=2/0");
        book.Recalculate();
        Is("another formula ends it", "A1 E3 G3 A5", Faults());

        // What a fault hangs on may be another cell: nothing is kept that has changed.
        book.History.Begin("Typing");
        sheet.SetValue(5, 2, "text");
        Is("the number beside the sum is a text now", "A1 E3 A5", Faults());
        book.History.Undo();
        Is("and a number again", "A1 E3 G3 A5", Faults());
        sheet.Enter(0, 1, "0");
        sheet.Enter(0, 0, "=1/B1");
        sheet.Enter(0, 1, "4");
        book.Recalculate();
        Is("no error after calculating", "E3 G3 A5", Faults());
        sheet.Enter(0, 1, "0");
        book.Recalculate();
        Is("an error again", "A1 E3 G3 A5", Faults());

        // The corner in the window.
        var window = new SheetWindow(sheet, 800, 400);
        var place = window.Bounds(new RangeRef(2, 4, 2, 4))!.Value;
        Is("in the corner", WindowPart.ErrorMark, window.HitTest(place.X + 1, place.Y + 1).Part);
        Is("the corner's cell", "E3", window.HitTest(place.X + 1, place.Y + 1).Cell.ToString());
        Is("its last pixel in the first row", WindowPart.ErrorMark, window.HitTest(place.X + 5.5, place.Y + 0.5).Part);
        Is("beside it", WindowPart.Cell, window.HitTest(place.X + 6.5, place.Y + 0.5).Part);
        Is("below it", WindowPart.Cell, window.HitTest(place.X + 3.5, place.Y + 3.5).Part);
        window.Zoom = 200;
        place = window.Bounds(new RangeRef(2, 4, 2, 4))!.Value;
        Is("twice as large", WindowPart.ErrorMark, window.HitTest(place.X + 11.5, place.Y + 0.5).Part);
        window.Zoom = 100;
        book.BackgroundChecking = false;
        place = window.Bounds(new RangeRef(2, 4, 2, 4))!.Value;
        Is("none where checking is off", WindowPart.Cell, window.HitTest(place.X + 1, place.Y + 1).Part);
        Is("asked for all the same", ErrorCheck.NumberAsText, sheet.ErrorMarks("E3"));
        book.BackgroundChecking = true;
        sheet.Merge(new RangeRef(2, 4, 3, 5));
        place = window.Bounds(new RangeRef(2, 4, 3, 5))!.Value;
        Is("merged cells have one", "E3", window.HitTest(place.X + 1, place.Y + 1) is { Part: WindowPart.ErrorMark } hit ? hit.Cell.ToString() : "none");
        Is("in their first corner alone", WindowPart.Cell, window.HitTest(place.X + 1, place.Bottom - 5).Part);

        // A blank cell of a table fails where its rule wants something in it.
        var second = book.AddSheet("Table");
        second.Enter(0, 0, "h");
        second.Enter(0, 1, "k");
        second.Enter(1, 0, "5");
        second.AddTable(new RangeRef(0, 0, 3, 1), "Orders");
        second.SetValidation("B2:B9", new DataValidation { Kind = ValidationKind.Whole, Operator = ComparisonOperator.GreaterThan, First = "3", IgnoreBlank = false });
        Is("blank cells of a table", "B2 B3 B4", string.Join(' ', second.ErrorMarks(new RangeRef(0, 0, 20, 20)).Select(f => f.Cell)));
        Is("the last of them", "B4", second.NextError(back: true)?.ToString());
        second.Enter(2, 1, "4");
        second.Enter(3, 1, "2");
        Is("one filled as wanted", "B2 B4", string.Join(' ', second.ErrorMarks(new RangeRef(0, 0, 20, 20)).Select(f => f.Cell)));

        // The file keeps what is ignored; the options are the program's.
        sheet.IgnoreErrors("A1:A5", ErrorCheck.EvaluatesToError | ErrorCheck.MisleadingFormat);
        var path = Path.Combine(folder, "errors.xlsx");
        book.Save(path);
        using (var again = Workbook.Open(path))
        {
            Is("ignored in the file", ErrorCheck.EvaluatesToError | ErrorCheck.MisleadingFormat, again.Sheets[0].IgnoredErrors("A5"));
            Is("nowhere else", ErrorCheck.None, again.Sheets[0].IgnoredErrors("A6"));
            Is("the options of a workbook opened", ErrorCheck.Usual, again.ErrorChecks);
        }
        sheet.Protect();
        Refused<InvalidOperationException>("on a protected sheet", () => sheet.IgnoreErrors("A1", ErrorCheck.All));
        Is("no marks on a protected sheet", "", Faults());
        Is("nor a fault to go to", null, sheet.NextError()?.ToString());
        Is("a cell fails its checks all the same", ErrorCheck.NumberAsText, sheet.ErrorChecks("E3"));
        sheet.Unprotect();
        Is("the marks again", "E3 G3 A5", Faults());
    }
}
