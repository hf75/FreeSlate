using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

/// <summary>
/// What needs no questions to Excel once it was measured and is easily broken: files saved with a password and as the
/// kind their name says, threads of comments, texts in several fonts, cells as text and HTML, the lists of validations,
/// the pages of an open workbook, parts for programs that run macros. Prints what is not as it should be.
/// </summary>
static class SmallCheck
{
    static int steps, wrong;

    /// <param name="names">Which of the steps in files of their own to take, and only those; none for all steps.</param>
    public static int Run(List<string> names)
    {
        (steps, wrong) = (0, 0);
        foreach (var more in XlsxCheck.Extensions.Steps.Where(s => names.Count == 0 || names.Contains(s.Name)))
        {
            var place = Directory.CreateTempSubdirectory("xlsxcheck").FullName;
            try
            {
                more.Run(place);
            }
            finally
            {
                Directory.Delete(place, true);
            }
            Console.WriteLine($"  {more.Name}: {more.Steps} steps, {more.Wrong} otherwise");
            (steps, wrong) = (steps + more.Steps, wrong + more.Wrong);
        }
        if (names.Count > 0)
            return wrong;
        var folder = Directory.CreateTempSubdirectory("xlsxcheck").FullName;
        try
        {
            Passwords(folder);
            Kinds(folder);
            Comments();
            Clipboard();
            Choices();
            Pages(folder);
            Texts(folder);
            Parts();
            Widths();
            Large();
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
        Made().Save(ods, "a");
        Is("a cell of .ods with a password", 42.0, Workbook.Open(ods, "a").Sheets[0]["A2"].Number);
        var binary = Path.Combine(folder, "kind.xlsb");
        Made().Save(binary);
        Is("what .xlsb opens as", WorkbookFormat.Binary, Workbook.Open(binary).Format);
        Is("a cell of .xlsb", 42.0, Workbook.Open(binary).Sheets[0]["A2"].Number);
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

    static void Clipboard()
    {
        var sheet = Workbook.Create("Data").Sheets[0];
        var text = "Item\t\"two\nlines \"\"and\"\" more\"\tplain \"quoted\"\r\n1.5\t\t50%\r\n=1+1\tTRUE\t#N/A\r\n";
        Is("cells pasted", "B2:D4", sheet.PasteText("B2", text).ToString());
        Is("a text of two lines", "two\nlines \"and\" more", sheet["C2"].Text);
        Is("a percentage", 0.5, sheet["D3"].Number);
        Is("a formula", "=1+1", sheet.Formula("B4"));
        sheet.Workbook.Recalculate();
        Is("cells copied", text.Replace("=1+1", "2", StringComparison.Ordinal), sheet.CopyText("B2:D4"));
        Is("a cell without anything", "\r\n", sheet.CopyText("Z9"));
        Is("one line without its break", "A9:B9", sheet.PasteText("A9", "x\ty").ToString());
        sheet.Merge("B2:C2");
        sheet.SetHyperlink("B3", "https://example.org/?a=1&b=2", "1.5", null);
        sheet.Format("D3", new FormatChange { Bold = true, Fill = CellFill.Solid(StyleColor.FromRgb(0xFFEE00)) });
        var html = sheet.CopyHtml("B2:D4");
        foreach (var part in new[] { " colspan=\"2\"", "<a href=\"https://example.org/?a=1&amp;b=2\">", "background:#ffee00", "font:bold 11pt" })
            Is("HTML with " + part, true, html.Contains(part, StringComparison.Ordinal));
        sheet.AutoFilter("B2:D4", 3, ColumnFilter.Equal("50%"));
        Is("rows a filter leaves", 2, sheet.CopyText("B2:D4").Split("\r\n").Length - 1);
    }

    static void Choices()
    {
        var sheet = Workbook.Create("Data", "Lists").Sheets[0];
        var lists = sheet.Workbook.Sheets[1];
        lists.PasteText("A1", "1/2/2026\n12.50\nthree");
        sheet.Workbook.Names.Set("Places", "Lists!$A$1:$A$3");
        sheet.SetValidation("A1", DataValidation.List("yes", "no", "7"));
        sheet.SetValidation("A2", DataValidation.ListFrom("Lists!$A$1:$A$3"));
        sheet.SetValidation("A3", DataValidation.ListFrom("Places"));
        sheet.SetValidation("A4", DataValidation.ListFrom("OFFSET(Lists!$A$1,1,0,2,1)"));
        sheet.SetValidation("A5", DataValidation.Whole(ComparisonOperator.GreaterThan, 1.0));
        string Told(string cell) => sheet.Choices(cell) is { } choices ? string.Join("|", choices.Select(c => c.Text)) : "none";
        Is("the entries of a text", "yes|no|7", Told("A1"));
        Is("the value of an entry", 7.0, sheet.Choices("A1")![2].Value.Number);
        Is("the entries of cells", "1/2/2026|12.5|three", Told("A2"));
        Is("the entries of a name", "1/2/2026|12.5|three", Told("A3"));
        Is("the entries of a formula", "12.5|three", Told("A4"));
        Is("the entries of another rule", "none", Told("A5"));
        Is("the entries of no rule", "none", Told("A6"));
    }

    static void Pages(string folder)
    {
        var book = Workbook.Create("Long", "Second", "Hidden");
        var sheet = book.Sheets[0];
        for (var r = 0; r < 120; r++)
        {
            for (var c = 0; c < 12; c++)
                sheet.SetValue(r, c, (double)(r * c));
        }
        sheet.PageSetup = sheet.PageSetup with { Header = new PageText("&F", "", "&P/&N") };
        book.Sheets[1].SetValue(0, 0, "two");
        book.Sheets[2].SetValue(0, 0, "three");
        book.Sheets[2].Visibility = SheetVisibility.Hidden;
        book.Culture = Culture.EnUS;
        var (path, now) = (Path.Combine(folder, "pages.xlsx"), new DateTime(2026, 1, 2));
        book.FileName = path;
        book.Save(path);
        Is("the pages of an open workbook", XlsxConverter.ToHtml(path, culture: System.Globalization.CultureInfo.GetCultureInfo("en-US"), printed: now), XlsxConverter.ToHtml(book, printed: now));
        Is("their number", 7, book.Pages().Count);
        Is("the cells of the pages", 1440, sheet.PageRanges().Sum(p => p.Rows * p.Columns));
        Is("a hidden sheet by its name", 1, book.Pages("Hidden").Count);
    }

    /// <summary>
    /// Texts in several fonts, formatted in part and as a whole; the results are Excel's own (measured), but for neighbors
    /// that look alike, which Excel sometimes leaves apart.
    /// </summary>
    static void Texts(string folder)
    {
        var book = Workbook.Create("Data");
        var (sheet, bold, red, blue) = (book.Sheets[0], new FormatChange { Bold = true }, StyleColor.FromRgb(0xFF0000), StyleColor.FromRgb(0x0000FF));
        var plain = sheet.Style(0, 0).Font;
        foreach (var r in new[] { 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 15, 16, 17, 18, 19 })
        {
            sheet[$"A{r}"] = "one two three";
            if (r is not (5 or 6 or 9))
                sheet.FormatText($"A{r}", 4, 3, bold);
        }
        sheet.Format("A2", new FormatChange { FontColor = red });
        sheet.Format("A3", bold);
        sheet.Format("A4", new FormatChange { Bold = false });
        sheet.FormatText("A5", 0, 3, new FormatChange { Italic = true });
        sheet.FormatText("A5", 4, 3, new FormatChange { FontColor = blue });
        sheet.FormatText("A6", 0, 13, bold);
        sheet["A7"] = "one two three";
        sheet.Format("A7", new FormatChange { FontName = "Arial", FontSize = 14 });
        sheet.FormatText("A7", 4, 3, new FormatChange { FontSize = 20 });
        sheet["A8"] = "x";
        sheet.FormatText("A9", 4, 3, new FormatChange { VerticalAlign = FontVerticalAlign.Superscript });
        sheet.FormatText("A9", 8, 50, new FormatChange { Underline = UnderlineStyle.Single });
        sheet.SetNamedStyle("A10", "20% - Accent2");
        sheet.ClearCells("A11", CellClear.Formats);
        sheet.Format("A12", new FormatChange { NumberFormat = "@" });
        sheet["A13"] = 1234;
        sheet.FormatText("A13", 0, 2, bold);
        sheet.SetFormula("A14", "\"one two\"");
        sheet.FormatText("A14", 0, 2, bold);
        sheet.FormatText("A15", 4, 3, new FormatChange { Bold = false });
        sheet.ReplaceText("A16", 4, 4, "");
        sheet.ReplaceText("A17", 5, 1, "XY");
        sheet.Format("A18", new FormatChange { FontName = "Arial" });
        sheet.Format("A19", new FormatChange { Italic = true });
        sheet.FormatText("A19", 0, 3, new FormatChange { Italic = false });
        sheet.SetTextRuns("B1", new RichTextRun("H", plain), new RichTextRun("2", plain with { VerticalAlign = FontVerticalAlign.Subscript }), new RichTextRun("O", plain));
        var wanted = new Dictionary<string, string>
        {
            ["A1"] = "one |two[b]| three", ["A2"] = "one [red]|two[b red]| three[red]", ["A3"] = "one two three[b]", ["A4"] = "one two three",
            ["A5"] = "one[i]| |two[blue]| three", ["A6"] = "one two three[b]", ["A7"] = "one [Arial 14]|two[Arial 20]| three[Arial 14]", ["A8"] = "x",
            ["A9"] = "one |two[^]| |three[u]", ["A10"] = "one two three", ["A11"] = "one |two[b]| three", ["A12"] = "one |two[b]| three", ["A13"] = "",
            ["A15"] = "one two three", ["A16"] = "one three", ["A17"] = "one |tXYo[b]| three", ["A18"] = "one [Arial]|two[Arial b]| three[Arial]",
            ["A19"] = "one| [i]|two[b i]| three[i]", ["B1"] = "H|2[v]|O",
        };
        var path = Path.Combine(folder, "texts.xlsx");
        book.Save(path);
        var again = Workbook.Open(path).Sheets[0];
        foreach (var (cell, runs) in wanted)
        {
            Is("the fonts of the text in " + cell, runs, Told(sheet, cell));
            Is("the same saved", runs, Told(again, cell));
        }
        Is("a number has one font", true, sheet.Style(12, 0).Font.Bold);
        Is("a formula has one font", true, sheet.Style(13, 0).Font.Bold);
        Is("the first piece is in the cell's font", "True False", $"{sheet.Style(4, 0).Font.Italic} {sheet.Style(18, 0).Font.Italic}");
        Is("HTML with a piece in its font", true, sheet.CopyHtml("A1").Contains("one <span style=\"font:bold 11pt", StringComparison.Ordinal));
        book.History.Begin("Bold");
        sheet.FormatText("A8", 0, 1, bold);
        sheet.FormatText("A1", 0, 3, bold);
        book.History.Undo();
        Is("the fonts taken back", "one |two[b]| three x", Told(sheet, "A1") + " " + Told(sheet, "A8"));

        string Told(Worksheet of, string cell) => string.Join("|", of.TextRuns(cell).Select(run =>
        {
            var font = run.Font;
            string?[] parts =
            [
                font.Name != plain.Name ? font.Name : null, font.Size != plain.Size ? $"{font.Size}" : null, font.Bold ? "b" : null, font.Italic ? "i" : null,
                font.Underline != UnderlineStyle.None ? "u" : null, font.VerticalAlign switch { FontVerticalAlign.Superscript => "^", FontVerticalAlign.Subscript => "v", _ => null },
                font.Color == red ? "red" : font.Color == blue ? "blue" : null,
            ];
            var told = string.Join(" ", parts.Where(p => p != null));
            return run.Text + (told.Length > 0 ? $"[{told}]" : "");
        }));
    }

    /// <summary>A workbook with a VBA project, as a program that runs macros would find it.</summary>
    static void Parts()
    {
        byte[] project = [1, 2, 3], changed = [4, 5];
        using var package = OpcPackage.Open(Workbook.Create("Data").ToArray());
        string Read(string part) => Encoding.UTF8.GetString(package.ReadBytes(part));
        void Write(string part, string from, string to) => package.Replace(part, Encoding.UTF8.GetBytes(Read(part).Replace(from, to, StringComparison.Ordinal)));
        Write(OpcPackage.ContentTypesPart, "<Default ", "<Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/><Default ");
        Write("/xl/_rels/workbook.xml.rels", "</Relationships>", "<Relationship Id=\"rId99\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>");
        Write("/xl/worksheets/sheet1.xml", "<sheetData", "<sheetPr codeName=\"First\"/><sheetData");
        package.Replace("/xl/vbaProject.bin", project);
        using var saved = new MemoryStream();
        package.Save(saved);
        var book = Workbook.Open(saved.ToArray());
        Is("a part of the file", "1 2 3", string.Join(" ", book.ReadPart("/xl/vbaProject.bin") ?? []));
        Is("its name among the others", true, book.PartNames.Contains("/xl/vbaProject.bin"));
        Is("no part", true, book.ReadPart("/xl/other.bin") == null);
        book.RenameSheet(book.Sheets[0], "Renamed");
        Is("the name macros use", "First", book.Sheets[0].CodeName);
        book.History.Begin("Macros");
        book.WritePart("/xl/vbaProject.bin", changed);
        Is("a part changed and saved", "4 5", string.Join(" ", Workbook.Open(book.ToArray()).ReadPart("/xl/vbaProject.bin") ?? []));
        book.History.Undo();
        Is("a changed part taken back", "1 2 3", string.Join(" ", book.ReadPart("/xl/vbaProject.bin") ?? []));
        foreach (var part in new[] { "/xl/workbook.xml", "/xl/worksheets/sheet1.xml", "/xl/none.bin" })
        {
            var refused = false;
            try
            {
                book.WritePart(part, changed);
            }
            catch (InvalidOperationException)
            {
                refused = true;
            }
            Is("no new content for " + part, true, refused);
        }
    }

    /// <summary>What is typed makes a column wide enough for its number, where nobody gave the column a width.</summary>
    static void Widths()
    {
        var book = Workbook.Create("Data", "Locked");
        book.Clock = () => new DateTime(2026, 12, 23, 9, 30, 0);
        var sheet = book.Sheets[0];
        var standard = sheet.ColumnWidth(0);
        sheet.Enter("A1", "12/24/2026 12:30");
        Is("a date typed is shown", "12/24/2026 12:30", sheet.Text(0, 0));
        Is("its column has grown", true, sheet.ColumnWidth(0) > standard);
        sheet.Enter("B1", "a rather long text that flows");
        Is("a text leaves its column", standard, sheet.ColumnWidth(1));
        sheet.SetColumnWidth("C", 5);
        sheet.Enter("C1", "12/24/2026");
        Is("a width given stays", "#####", sheet.Text(0, 2));
        sheet.Enter("D1", "=NOW()");
        Is("a formula waits for its value", standard, sheet.ColumnWidth(3));
        book.Recalculate();
        Is("then its column has grown", "12/23/2026 9:30", sheet.Text(0, 3));
        sheet.SetValue(0, 4, 46380.5);
        sheet.Format("E1", new FormatChange { NumberFormat = "yyyy-mm-dd hh:mm" });
        Is("a format makes room, too", "2026-12-24 12:00", sheet.Text(0, 4));
        book.History.Begin();
        sheet.Enter("F1", "12/24/2026 12:30");
        book.History.Undo();
        Is("taken back with what was typed", standard, sheet.ColumnWidth(5));
        var locked = book.Sheets[1];
        locked.Format("A1:B9", new FormatChange { Locked = false });
        locked.Protect();
        locked.Enter("A1", "12/24/2026 12:30");
        Is("a protected sheet keeps its columns", locked.StandardWidth, locked.ColumnWidth(0));
    }

    /// <summary>What is asked at every key pressed has to be answered at once, also in long lists.</summary>
    static void Large()
    {
        var sheet = Workbook.Create("Data").Sheets[0];
        for (var r = 1; r <= 200_000; r++)
        {
            sheet.SetValue(r, 1, (double)r);
            sheet.SetValue(r, 2, "text " + r);
        }
        // The time of the processor and not of the clock: other work on the machine does not count.
        var before = Environment.CpuUsage.TotalTime;
        Is("the cells around one of a long list", "B2:C200001", sheet.CurrentRegion(100_000, 1).ToString());
        Is("the end of a long list", "B200001", sheet.Jump(5, 1, Direction.Down).ToString());
        Is("back from below it", "B200001", sheet.Jump(Grid.Rows - 1, 1, Direction.Up).ToString());
        Is("the entry of a long list", "text 77777", sheet.CompleteEntry(200_001, 2, "Text 77777"));
        Is("the texts of a long list", 1, sheet.Special("A1:Z300000", SpecialCells.Constants, ValueKind.Text).Count);
        for (var r = 0; r < 100; r++)
            sheet.Enter(r, 4, "12/24/2026 12:30");
        Is("a hundred entries beside a long list", "12/24/2026 12:30", sheet.Text(99, 4));
        Is("in no more than two seconds", true, (Environment.CpuUsage.TotalTime - before).TotalSeconds < 2);
    }
}
