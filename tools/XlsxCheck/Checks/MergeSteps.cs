using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>Copies of a shared workbook that become one again, histories that are shortened, and what nobody sees in a workbook (the cells as Excel 16 has them, see vbaexcel3/25-inspecting).</summary>
sealed class MergeSteps : SmallSteps
{
    public override string Name => "merging";

    static string Held(Worksheet sheet) => string.Join(' ', sheet.FilledCells().Select(c => c.Cell + "=" + (sheet.Formula(c.Row, c.Column) ?? sheet[c.Row, c.Column].ToString())));

    static Workbook Made(string user, DateTime day)
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        for (var row = 0; row < 5; row++)
            (sheet[row, 0], sheet[row, 2]) = (1, "x");
        sheet.SetFormula("B1", "SUM(A1:A5)");
        (book.UserName, book.Clock) = (user, () => day);
        book.Share();
        return book;
    }

    static Workbook Again(Workbook book, string user, DateTime day)
    {
        var copy = Workbook.Open(book.ToArray());
        (copy.UserName, copy.Clock) = (user, () => day);
        return copy;
    }

    public override void Run(string folder)
    {
        var day = new DateTime(2026, 3, 1, 9, 0, 0);
        using var own = Made("Ada", day);
        using var copy = Again(own, "Bob", day.AddHours(1));
        var there = copy.Sheets[0];
        (there[0, 0], there[1, 0]) = (20, 21);
        there.SetFormula("D4", "A4*2");
        there.InsertRows(2, 1);
        there[2, 2] = "new";
        there.ClearCells(new RangeRef(5, 2, 5, 2), CellClear.Contents);
        var first = copy.AddSheet("First", before: there);
        first[0, 0] = "on a new sheet";
        using var saved = Again(copy, "Bob", day.AddHours(1));

        var here = own.Sheets[0];
        (here[0, 0], here[3, 0]) = (10, 13);
        here.InsertRows(0, 1);
        here[8, 4] = "own";
        Is("changes taken over", true, own.MergeChanges(saved) > 0);
        Is("the sheet after merging", "A2=20 B2==SUM(A2:A7) C2=x A3=21 C3=x C4=new A5=1 C5=x A6=13 C6=x D6==A6*2 A7=1 E10=own", Held(own.Sheets[^1]));
        Is("the sheet the copy added", "A1=on a new sheet", Held(own.Sheets[0]));
        Is("shared", true, own.IsShared);
        Is("merged once more", 0, own.MergeChanges(saved));
        using (var again = Again(own, "Ada", day.AddHours(2)))
        {
            Is("after saving", Held(own.Sheets[^1]), Held(again.Sheets[^1]));
            Is("who changed A2", "Bob", again.TrackedChanges().Last(c => c.Sheet == again.Sheets[^1] && c.Ranges is [{ Row: 1, Column: 0 }]).Who);
            Is("merged once more after saving", 0, again.MergeChanges(saved));
        }
        using var foreign = Made("Eve", day);
        Refused<InvalidOperationException>("no copy of it", () => own.MergeChanges(foreign));
        using var plain = Workbook.Create();
        Refused<InvalidOperationException>("not shared", () => own.MergeChanges(plain));

        Forgotten(day);
        Unseen();
    }

    void Forgotten(DateTime day)
    {
        using var book = Made("Ada", day);
        for (var i = 1; i <= 4; i++)
        {
            var now = day.AddDays(10 * i);
            (book.Clock, book.Sheets[0][0, 0]) = (() => now, i);
            book.ToArray();
        }
        Is("days", 30, book.HistoryDays);
        var bytes = book.ToArray();
        int Users(Workbook b) => b.TrackedChanges().Count(c => c.Ranges is [{ Row: 0, Column: 0 }]);
        using (var all = Workbook.Open(bytes))
        {
            all.Clock = () => day.AddDays(41);
            var before = Users(all);
            Is("changes of thirty days", "03-21 03-31 04-10", string.Join(' ', all.TrackedChanges().Select(c => c.Time.ToString("MM-dd", System.Globalization.CultureInfo.InvariantCulture))));
            Is("forgotten", 1, all.ForgetChanges(15));
            Is("fewer changes", true, Users(all) < before);
            all.ForgetChanges(1);
            Is("the last save stays", 1, Users(all));
            all.HistoryDays = 5;
            using var kept = Workbook.Open(all.ToArray());
            Is("days kept", 5, kept.HistoryDays);
        }
        using var none = Workbook.Create();
        Is("days of one that is not shared", 0, none.HistoryDays);
        Refused<InvalidOperationException>("not shared", () => none.ForgetChanges(1));
    }

    void Unseen()
    {
        using var book = Workbook.Create("Data", "Gone");
        var sheet = book.Sheets[0];
        (sheet[0, 0], sheet[2, 0], sheet[0, 3], book.Sheets[1][0, 0]) = (1, 5, 7, 3);
        sheet.HideRows(2, 2);
        sheet.HideColumns(3, 3);
        book.Sheets[1].Visibility = SheetVisibility.Hidden;
        sheet.PageSetup = sheet.PageSetup with { Header = new PageText("", "Top", "") };
        foreach (var (kind, count) in new[] { (UnseenContent.CustomXml, 0), (UnseenContent.HeadersAndFooters, 1), (UnseenContent.HiddenLines, 2), (UnseenContent.HiddenSheets, 1), (UnseenContent.HiddenObjects, 0) })
        {
            Is(kind + " counted", count, book.CountUnseen(kind));
            Is(kind + " removed", count, book.RemoveUnseen(kind));
            Is(kind + " left", 0, book.CountUnseen(kind));
        }
        using var again = Workbook.Open(book.ToArray());
        Is("what is left", "Data: A1=1", string.Join(' ', again.Sheets.Select(s => s.Name + ": " + Held(s))));
    }
}
