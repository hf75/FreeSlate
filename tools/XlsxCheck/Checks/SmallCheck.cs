using System.IO.Compression;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

/// <summary>
/// What needs no questions to Excel once it was measured and is easily broken: files saved with a password and as the
/// kind their name says, threads of comments. Prints what is not as it should be.
/// </summary>
static class SmallCheck
{
    static int steps, wrong;

    public static int Run()
    {
        (steps, wrong) = (0, 0);
        var folder = Directory.CreateTempSubdirectory("xlsxcheck").FullName;
        try
        {
            Passwords(folder);
            Kinds(folder);
            Comments();
        }
        finally
        {
            Directory.Delete(folder, true);
        }
        Console.WriteLine($"small: {steps} steps, {wrong} otherwise");
        return wrong;
    }

    static void Is<T>(string what, T wanted, T got)
    {
        steps++;
        if (EqualityComparer<T>.Default.Equals(wanted, got))
            return;
        wrong++;
        Console.WriteLine($"  {what}: wanted {wanted}, got {got}");
    }

    static void Refused<T>(string what, Action step) where T : Exception
    {
        steps++;
        try
        {
            step();
        }
        catch (T)
        {
            return;
        }
        wrong++;
        Console.WriteLine($"  {what}: not refused");
    }

    static Workbook Made()
    {
        var book = Workbook.Create("Data", "Other");
        book.Sheets[0].SetValue(0, 0, 21.0);
        book.Sheets[0].SetFormula("A2", "A1*2");
        book.Calculate();
        return book;
    }

    static void Passwords(string folder)
    {
        foreach (var password in new[] { "a", "Grün & 漢字", new string('x', 255) })
        {
            var path = Path.Combine(folder, "locked.xlsx");
            Made().Save(path, password);
            Refused<PasswordException>("a file with a password opens without one", () => Workbook.Open(path));
            Refused<PasswordException>("a file with a password opens with another", () => Workbook.Open(File.ReadAllBytes(path), "b"));
            Is("a cell behind a password", 42.0, Workbook.Open(File.ReadAllBytes(path), password).Sheets[0]["A2"].Number);
        }
    }

    static void Kinds(string folder)
    {
        foreach (var (extension, type) in new[] { (".xlsx", "openxmlformats-officedocument.spreadsheetml.sheet.main"), (".xltx", "openxmlformats-officedocument.spreadsheetml.template.main"),
            (".xlsm", "ms-excel.sheet.macroEnabled.main"), (".xltm", "ms-excel.template.macroEnabled.main"), (".xlam", "ms-excel.addin.macroEnabled.main") })
        {
            var path = Path.Combine(folder, "kind" + extension);
            Made().Save(path);
            using (var zip = ZipFile.OpenRead(path))
            using (var types = new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open()))
                Is("the type of " + extension, true, types.ReadToEnd().Contains(type, StringComparison.Ordinal));
            Is("a cell of " + extension, 42.0, Workbook.Open(path).Sheets[0]["A2"].Number);
        }
        var ods = Path.Combine(folder, "kind.ods");
        Made().Save(ods);
        Is("what .ods opens as", WorkbookFormat.OpenDocument, Workbook.Open(ods).Format);
        Is("a cell of .ods", 42.0, Workbook.Open(ods).Sheets[0]["A2"].Number);
        Refused<NotSupportedException>(".ods with a password", () => Made().Save(ods, "a"));
        Refused<NotSupportedException>(".xlsb", () => Made().Save(Path.Combine(folder, "kind.xlsb")));
    }

    static void Comments()
    {
        static string Told(Worksheet sheet) => string.Join("; ", sheet.Comments.Select(t => $"{t.Cell}{(t.Resolved ? " done" : "")}: {string.Join(" / ", t.Comments.Select(c => $"{c.Author} {c.Text}"))}"));
        var book = Made();
        var sheet = book.Sheets[0];
        book.Clock = () => new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc).ToLocalTime();
        var first = sheet.AddComment("B2", "Right?", "Anna");
        first.Reply("Yes,\nit is.", "Ben");
        first.Reply("Thanks <all> & more", "Anna");
        var second = sheet.AddComment("D5", "done", "Ben");
        second.Resolved = true;
        sheet.SetNote("F6", "a note", "Carl");
        Refused<InvalidOperationException>("a reply to a thread that is resolved", () => second.Reply("late", "Ben"));
        Refused<InvalidOperationException>("a second thread at a cell", () => sheet.AddComment("B2", "again", "Ben"));
        Refused<InvalidOperationException>("a thread beside a note", () => sheet.AddComment("F6", "again", "Ben"));
        Refused<InvalidOperationException>("a note beside a thread", () => sheet.SetNote("B2", "again", "Ben"));
        Is("threads", "B2: Anna Right? / Ben Yes,\nit is. / Anna Thanks <all> & more; D5 done: Ben done", Told(sheet));
        sheet.InsertRows(1, 1);
        first.Edit(1, "Yes.");
        first.DeleteReply(2);
        var changed = "B3: Anna Right? / Ben Yes.; D6 done: Ben done";
        Is("threads changed and moved", changed, Told(sheet));
        book.History.Begin("more");
        sheet.AddComment("H9", "undone", "Dora");
        second.Delete();
        Is("a thread taken away and one more", "B3: Anna Right? / Ben Yes.; H9: Dora undone", Told(sheet));
        book.History.Undo();
        Is("threads undone", changed, Told(sheet));
        var again = Workbook.Open(book.ToArray());
        Is("threads saved", changed, Told(again.Sheets[0]));
        Is("the time of a comment", new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc).ToLocalTime(), again.Sheets[0].Comments[0].Comments[0].Date);
        Is("the notes beside threads", "F7 a note", string.Join("; ", again.Sheets[0].Notes.Select(n => $"{n.Cell} {n.Text}")));
        Is("found in comments", 1, again.Sheets[0].FindAll("yes", new FindOptions { In = FindIn.Comments }).Count);
        foreach (var thread in again.Sheets[0].Comments.ToList())
            thread.Delete();
        Is("parts of threads left", 0, Workbook.Open(again.ToArray()).Package.PartNames.Count(n => n.Contains("threadedComment", StringComparison.Ordinal)));
        Refused<InvalidOperationException>("a thread that is gone", () => _ = first.Sheet.Comments[0].Text + again.Sheets[0].Comments.First().Text);
        Is("threads as notes of .ods", "B3 Anna: Right?\nBen: Yes.|D6 Ben: done|F7 a note", string.Join("|", Workbook.OpenOds(book.ToOds()).Sheets[0].Notes.OrderBy(n => n.Cell.Row).Select(n => $"{n.Cell} {n.Text}")));
    }
}
