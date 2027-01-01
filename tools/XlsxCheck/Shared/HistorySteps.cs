using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Sharing;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Shared;

/// <summary>
/// The history of shared workbooks: what the engine keeps of the changes in questions/history, how it lists them, accepts and rejects
/// them, held against what Excel says to the same; the last on the engine's own history and on the one Excel wrote. Then what needs no
/// questions: undoing all of it, sharing and its protection, and damaged and hostile histories.
/// </summary>
sealed class HistorySteps : SmallSteps
{
    public override string Name => "history";

    public override void Run(string folder)
    {
        AsExcel();
        Formats();
        Sharing();
        Beside();
        Saving(folder);
        Hostile();
    }

    void AsExcel()
    {
        foreach (var script in HistoryBlock.Scripts())
        {
            var answers = HistoryAnswers.Load(script);
            foreach (var block in HistoryBlock.Read(script))
            {
                var name = $"{Path.GetFileNameWithoutExtension(script)}/{block.Name}";
                if (!answers.TryGetValue(block.Name, out var answer) || answer.Hash != block.Hash)
                {
                    Is($"{name}: Excel was asked (XlsxCheck history-truth)", true, false);
                    continue;
                }
                try
                {
                    Of(name, block, answer);
                    Undone(name, block);
                }
                catch (Exception e) when (e is not OutOfMemoryException) { Is(name, "no failure", e.ToString()); }
            }
        }
    }

    void Of(string name, HistoryBlock block, HistoryAnswer answer)
    {
        var start = HistoryEngine.Base(block);
        var (file, refused) = HistoryEngine.Make(block, start);
        Is(name, "", HistoryAnswers.Difference(answer.Facts, HistoryEngine.Facts(block, start, file, refused), block.Otherwise, true));
        var theirs = HistoryFacts.WithLogs(file, answer.Saves);
        for (var i = 0; i < block.Questions.Count; i++)
        {
            var question = block.Questions[i];
            Is($"{name}: {question.Source}", "", HistoryAnswers.Difference(answer.Answers[i].Facts, HistoryEngine.Ask(block, question, file), question.Otherwise, false));
            Is($"{name}, Excel's history: {question.Source}", "", HistoryAnswers.Difference(answer.Answers[i].Facts, HistoryEngine.Ask(block, question, theirs), question.Otherwise, false));
        }
    }

    // ---------------------------------------------------------------- formats

    /// <summary>
    /// The formats a history tells: a copy is made of a shared workbook and changed, and merged with it again it has to come to the
    /// same formats, by what the engine writes of them and by what Excel wrote for the same changes.
    /// </summary>
    void Formats()
    {
        var script = HistoryBlock.Scripts().Single(s => s.EndsWith("07-looks.txt", StringComparison.Ordinal));
        var answers = HistoryAnswers.Load(script);
        foreach (var block in HistoryBlock.Read(script))
        {
            byte[] start;
            using (var book = Workbook.Open(HistoryEngine.Base(block)))
            {
                book.Share();
                start = book.ToArray();
            }
            var (file, _) = HistoryEngine.Make(block, start);
            using var copy = Workbook.Open(file);
            Is($"formats: {block.Name}", "", Merged(start, file, copy));
            if (answers.TryGetValue(block.Name, out var answer) && answer.Hash == block.Hash)
                Is($"formats: {block.Name}: Excel's history", "", Merged(start, HistoryFacts.WithLogs(file, answer.Saves), copy));
        }

        static string Merged(byte[] start, byte[] file, Workbook wanted)
        {
            using var book = Workbook.Open(start);
            using var copy = Workbook.Open(file);
            book.MergeChanges(copy);
            var other = new List<string>();
            foreach (var sheet in wanted.Sheets)
            {
                var merged = book.Sheet(sheet.Name)!;
                foreach (var (r, c) in Enumerable.Range(0, 65).SelectMany(r => Enumerable.Range(0, 30).Select(c => (r, c))).Append((Grid.Rows - 1, 2)).Append((2, Grid.Columns - 1)))
                {
                    var (want, have) = (Look(sheet, r, c), Look(merged, r, c));
                    if (want != have)
                        other.Add($"\n      {sheet.Name}!{new CellRef(r, c)}: {want}\n        merged: {have}");
                }
            }
            return string.Concat(other.Take(5));
        }

        // A line between two cells is one line, whichever of the two has it.
        static string Look(Worksheet sheet, int r, int c)
        {
            var style = sheet.Style(r, c);
            var lines = style.Border;
            static BorderEdge Line(BorderEdge own, BorderEdge? other) => own.Style != BorderStyle.None || other is not { } there ? own : there;
            return $"{style.NumberFormatCode} {style.Font} {style.Fill} {style.Alignment} {style.Protection} {Line(lines.Left, c > 0 ? sheet.Style(r, c - 1).Border.Right : null)} {Line(lines.Right, c < Grid.Columns - 1 ? sheet.Style(r, c + 1).Border.Left : null)} "
                + $"{Line(lines.Top, r > 0 ? sheet.Style(r - 1, c).Border.Bottom : null)} {Line(lines.Bottom, r < Grid.Rows - 1 ? sheet.Style(r + 1, c).Border.Top : null)} {lines.Diagonal} {lines.DiagonalUp} {lines.DiagonalDown}";
        }
    }

    // ---------------------------------------------------------------- undone and done again

    /// <summary>What a workbook that is not saved says: whether it is shared, its cells and names, and the changes it lists.</summary>
    static string State(Workbook book)
    {
        var said = new StringBuilder($"shared {book.IsShared} protected {book.IsSharingProtected}\n");
        foreach (var (key, value) in HistoryFacts.Cells(book, true))
            said.Append(key).Append('\t').Append(value).Append('\n');
        foreach (var change in book.TrackedChanges())
            said.Append($"{change.Number}\t{change.Who}\t{change.Change}\t{change.SheetNames}\t{change.Place}\t{change.Old}\t{change.New}\t{change.Reviewed}\n");
        return said.ToString();
    }

    /// <summary>Shares a block's workbook, changes it as its users do, and accepts and rejects, each a step that is undone and done again.</summary>
    void Undone(string name, HistoryBlock block)
    {
        using var book = Workbook.Open(HistoryEngine.Base(block));
        book.Culture = Culture.DeDE;
        book.Clock = () => HistoryBlock.Time(0);
        var steps = new List<(string Name, Action Do)> { ("share", book.Share) };
        var sheet = book.Sheets[0].Name;
        foreach (var (user, lines) in block.Turns)
        {
            var first = true;
            foreach (var line in lines)
            {
                var begins = first;
                first = false;
                steps.Add(($"{user}: {line.Source}", () =>
                {
                    if (begins)
                        (book.UserName, sheet) = (user, book.Sheets[0].Name);
                    var on = book.Sheet(sheet)!;
                    HistoryEngine.Do(book, ref on, line);
                    sheet = on.Name;
                }));
            }
            // What was changed becomes part of the history by being reviewed.
            steps.Add(($"{user} accepted", () => book.AcceptChanges(new TrackedChangeFilter { Who = user })));
        }
        steps.Add(("reject", () => book.RejectChanges()));
        steps.Add(("protect", () => book.ProtectSharing("word")));
        steps.Add(("unprotect", () => book.UnprotectSharing("word")));
        steps.Add(("stop", book.StopSharing));
        // The state before each step that can be undone; some are of formats a state does not tell.
        var before = new List<string> { State(book) };
        foreach (var (what, step) in steps)
        {
            book.History.Begin(what);
            var refused = false;
            try { step(); }
            catch (InvalidOperationException) { refused = true; }
            var state = State(book);
            if (refused)
                Is($"{name}: {what}, refused, changes nothing", before[^1], state);
            if (book.History.Steps.Count == before.Count)
                before.Add(state);
            else
                Is($"{name}: {what} is a step", before[^1], state);
        }
        for (var i = before.Count - 2; i >= 0; i--)
        {
            Is($"{name}: a step can be undone", true, book.History.Undo());
            Is($"{name}: undone to {i}", before[i], State(book));
        }
        for (var i = 1; i < before.Count; i++)
        {
            Is($"{name}: a step can be done again", true, book.History.Redo());
            Is($"{name}: done again to {i}", before[i], State(book));
        }
    }

    // ---------------------------------------------------------------- sharing

    static Workbook New(string user = "Ann")
    {
        var book = Workbook.Create("Data", "More");
        book.UserName = user;
        book.FileName = "Shared.xlsx";
        book.Clock = () => HistoryBlock.Time(0);
        book.Sheets[0].SetValue(0, 0, 1);
        return book;
    }

    /// <summary>
    /// What cells have beside contents, formats and notes, in a shared workbook: Excel leaves merged cells, formats by condition,
    /// validations and links as they are where cells are cleared, copied or filled, and a move to another sheet loses them. The
    /// sheet has A1:F3 yellow, a validation of A1:A3, a format by condition of B1:B3, C1:C2 merged, a link in D1, a note at E1.
    /// </summary>
    void Beside()
    {
        const string All = "C1:C2 | B1:B3 | A1:A3 | D1", Notes = " | E1";
        Of("nothing", s => { }, All + Notes);
        Of("A1:F3 cleared", s => s.ClearCells("A1:F3"), All + " | ");
        Of("the contents of A1:F3 cleared", s => s.ClearCells("A1:F3", CellClear.Contents), All + Notes);
        Of("the formats of A1:F3 cleared", s => s.ClearCells("A1:F3", CellClear.Formats), All + Notes);
        Of("A1:B2 cleared", s => s.ClearCells("A1:B2"), All + Notes);
        Of("D1 cleared", s => s.ClearCells("D1"), All + Notes);
        Of("A1:F3 copied to J1", s => s.CopyCells("A1:F3", "J1"), All + Notes + ",N1");
        Of("A1:B3 copied to the other sheet", s => s.CopyCells("A1:B3", s.Workbook.Sheets[1], "A1"), All + Notes);
        Of("H1 copied to A1:B2", s => s.CopyCells("H1", "A1:B2"), All + Notes);
        Of("H1 copied to D1", s => s.CopyCells("H1", "D1"), All + Notes);
        Of("A1:B3 moved to J1", s => s.MoveCells("A1:B3", "J1"), "C1:C2 | K1:K3 | J1:J3 | D1" + Notes);
        Of("C1:C2 moved to J1", s => s.MoveCells("C1:C2", "J1"), "J1:J2 | B1:B3 | A1:A3 | D1" + Notes);
        Of("D1:E1 moved to J1", s => s.MoveCells("D1:E1", "J1"), "C1:C2 | B1:B3 | A1:A3 | J1 | K1");
        Of("A1:B3 moved to the other sheet", s => s.MoveCells("A1:B3", s.Workbook.Sheets[1], "A1"), "C1:C2 |  |  | D1" + Notes);
        Of("the second row deleted", s => s.DeleteRows(1), " | B1:B2 | A1:A2 | D1" + Notes);
        Of("a row put in at the second", s => s.InsertRows(1), "C1:C3 | B1:B4 | A1:A4 | D1" + Notes);
        Of("A3:B3 filled down to the sixth row", s => s.FillDown("A3:B6"), All + Notes);
        Of("C1:C2 filled to the right", s => s.FillRight("C1:D2"), All + Notes);

        void Of(string what, Action<Worksheet> change, string wanted)
        {
            using var book = New();
            var sheet = book.Sheets[0];
            for (var column = 0; column < 8; column++)
                sheet.SetValue(0, column, column);
            sheet.Format("A1:F3", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) });
            sheet.SetValidation("A1:A3", new DataValidation { Kind = ValidationKind.Whole, First = "1", Second = "9" });
            sheet.AddConditionalFormat("B1:B3", ConditionalRule.Cell(ComparisonOperator.GreaterThan, 3) with { Look = new FormatChange { Bold = true } });
            sheet.Merge("C1:C2");
            sheet.SetHyperlink("D1", "https://example.com/");
            sheet.SetNote("E1", "a word");
            book.Share();
            change(sheet);
            using var saved = Workbook.Open(book.ToArray());
            Is($"cells of a shared workbook: {what}", wanted, Have(saved.Sheets[0]));
            if (what.StartsWith("the formats", StringComparison.Ordinal))
                Is($"cells of a shared workbook: {what}: what stays yellow", "C1,C2", string.Join(",", new[] { "A1", "B2", "C1", "C2", "D1" }.Where(c => saved.Sheets[0].Style(c).Fill != saved.Sheets[1].Style("A1").Fill)));
            if (what.EndsWith("other sheet", StringComparison.Ordinal))
                Is($"cells of a shared workbook: {what}: what the other has", " |  |  |  | ", Have(saved.Sheets[1]));
        }

        static string Have(Worksheet sheet) => string.Join(" | ",
            string.Join(",", sheet.MergedRanges), string.Join(",", sheet.ConditionalRules.SelectMany(f => f.Ranges)), string.Join(",", sheet.Validations.SelectMany(v => v.Ranges)),
            string.Join(",", sheet.Hyperlinks.Select(l => l.Range)), string.Join(",", sheet.Notes.Select(n => n.Cell)));
    }

    static List<string> Parts(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        return [.. zip.Entries.Select(e => e.FullName).Order(StringComparer.Ordinal)];
    }

    static string Text(byte[] file, string part)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(zip.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }

    void Sharing()
    {
        using var book = New();
        Is("not shared", false, book.IsShared);
        Is("not shared: no changes", 0, book.TrackedChanges().Count);
        Refused<InvalidOperationException>("not shared: accepting", () => book.AcceptChanges());
        Refused<InvalidOperationException>("not shared: rejecting", () => book.RejectChanges());
        var plain = Parts(book.ToArray());
        book.StopSharing();
        book.Share();
        Is("shared", true, book.IsShared);
        Refused<InvalidOperationException>("sharing twice", book.Share);
        Is("shared: nobody has it open", 0, book.SharedUsers.Count);
        Is("shared: rejecting nothing", 0, book.RejectChanges());
        var shared = book.ToArray();
        Is("shared: parts", "xl/revisions/_rels/revisionHeaders.xml.rels xl/revisions/revisionHeaders.xml xl/revisions/revisionLog1.xml xl/revisions/userNames.xml", string.Join(" ", Parts(shared).Except(plain)));
        Is("shared: saved again without a change", Text(shared, "xl/revisions/revisionHeaders.xml"), Text(Workbook.Open(shared).ToArray(), "xl/revisions/revisionHeaders.xml"));

        // The protection of the sharing.
        book.ProtectSharing("word");
        Is("protected", true, book.IsSharingProtected);
        Is("protected: said by the history", true, Text(book.ToArray(), "xl/revisions/revisionHeaders.xml").Contains("protected=\"1\"", StringComparison.Ordinal));
        Refused<InvalidOperationException>("protected: twice", () => book.ProtectSharing("other"));
        Refused<InvalidOperationException>("protected: stopping", book.StopSharing);
        using (var again = Workbook.Open(book.ToArray()))
        {
            Is("protected: opened again", true, again.IsSharingProtected);
            Refused<PasswordException>("protected: no password", () => again.UnprotectSharing());
            Refused<PasswordException>("protected: another password", () => again.UnprotectSharing("Word"));
            again.UnprotectSharing("word");
            Is("protected no longer", false, again.IsSharingProtected);
            Is("protected no longer: shared still", true, again.IsShared);
            Is("protected no longer: nothing left of it", false, Text(again.ToArray(), "xl/workbook.xml").Contains("workbookProtection", StringComparison.Ordinal) || Text(again.ToArray(), "xl/revisions/revisionHeaders.xml").Contains("protected", StringComparison.Ordinal));
            again.StopSharing();
            Is("stopped", false, again.IsShared);
            Is("stopped: parts", string.Join(" ", plain), string.Join(" ", Parts(again.ToArray())));
            Is("stopped: nothing names them", false, Text(again.ToArray(), "[Content_Types].xml").Contains("evision", StringComparison.Ordinal) || Text(again.ToArray(), "xl/_rels/workbook.xml.rels").Contains("evision", StringComparison.Ordinal));
            again.Sheets[0].Merge("A1:B2");
        }
        using (var alone = New())
        {
            alone.ProtectSharing();
            Is("protecting shares", true, alone.IsShared && alone.IsSharingProtected);
            alone.UnprotectSharing();
        }

        // What Excel does not share.
        using var table = New();
        table.Sheets[0].SetValue(0, 0, "Head");
        table.Sheets[0].AddTable("A1:B3");
        Refused<InvalidOperationException>("a table is not shared", table.Share);
        Refused<InvalidOperationException>("nor by its protection", () => table.ProtectSharing());
        Is("and nothing is left of it", false, table.IsShared || table.IsSharingProtected);
        using var nameless = New();
        nameless.RemovesPersonalInformation = true;
        Refused<InvalidOperationException>("a workbook saved without names is not shared", nameless.Share);
        nameless.RemovesPersonalInformation = false;
        nameless.Share();
        nameless.RemovesPersonalInformation = true;
        nameless.Sheets[0].SetValue(0, 0, 2);
        Is("one that gets the option while it is shared: its history has the names", "Ann", Workbook.Open(nameless.ToArray()).TrackedChanges().Single().Who);
    }

    // ---------------------------------------------------------------- saving

    /// <summary>What saving adds to a history: each change once, whichever way the workbook is saved, and none that was undone.</summary>
    void Saving(string folder)
    {
        using var book = New();
        book.Share();
        var data = book.Sheets[0];
        int Saves(byte[] file) => HistoryFacts.Count(file);
        string Log(byte[] file) => string.Join("|", HistoryFacts.Saves(file, 1).SelectMany(s => s.Skip(1)));
        const string Two = "log <rcc rId=\"1\" sId=\"1\"><oc r=\"A1\"><v>1</v></oc><nc r=\"A1\"><v>2</v></nc></rcc>", Three = "log <rcc rId=\"2\" sId=\"1\"><oc r=\"A1\"><v>2</v></oc><nc r=\"A1\"><v>3</v></nc></rcc>";
        data.SetValue(0, 0, 2);
        var first = book.ToArray();
        Is("saved: a change", Two, Log(first));
        Is("saved again: the change once", Two, Log(book.ToArray()));
        using (var stream = new MemoryStream())
        {
            book.Save(stream);
            Is("saved to a stream: the change once", Two, Log(stream.ToArray()));
        }
        var path = Path.Combine(folder, "Shared.xlsx");
        book.Save(path);
        Is("saved to a file: the change once", Two, Log(File.ReadAllBytes(path)));
        data.SetValue(0, 0, 3);
        Is("changed after: a save more", Two + "|" + Three, Log(book.ToArray()));
        Is("changed after: three times saved", 3, Saves(book.ToArray()));
        Is("the workbook knows of none until they are reviewed", 0, book.TrackedChanges().Count(c => c.Number > 2));

        // The user is the one who saves.
        using (var other = Workbook.Open(first))
        {
            other.UserName = "Ben";
            other.Sheets[0].SetFormula("B1", "=A1*2");
            using var after = Workbook.Open(other.ToArray());
            Is("two users", "Ann, Ben", string.Join(", ", after.TrackedChanges().Select(c => c.Who)));
            Is("two users: the second one's formula", "=A1*2", after.TrackedChanges()[1].New);
            Is("two users: since Ann saved", 1, after.TrackedChanges(new TrackedChangeFilter { SinceSaveOf = "ann" }).Count);
            Is("two users: everyone but Ben", 1, after.TrackedChanges(new TrackedChangeFilter { But = "BEN" }).Count);
        }

        // What was undone before the workbook is saved is no change.
        using (var undone = New())
        {
            undone.Share();
            undone.History.Begin("typing");
            undone.Sheets[0].SetValue(4, 4, 5);
            undone.History.Begin("a row");
            undone.Sheets[0].InsertRows(0);
            undone.History.Undo();
            undone.History.Undo();
            Is("undone: no change", 1, Saves(undone.ToArray()));
            undone.History.Redo();
            Is("done again: one", "log <rcc rId=\"1\" sId=\"1\"><nc r=\"E5\"><v>5</v></nc></rcc>", Log(undone.ToArray()));
            undone.History.Undo();
            Is("undone after it was saved: a change back", "log <rcc rId=\"1\" sId=\"1\"><nc r=\"E5\"><v>5</v></nc></rcc>|log <rcc rId=\"2\" sId=\"1\"><oc r=\"E5\"><v>5</v></oc><nc r=\"E5\"/></rcc>".Replace("\"/>", "\" />", StringComparison.Ordinal), Log(undone.ToArray()));
        }

        // A workbook that is not shared any more keeps nothing.
        book.StopSharing();
        data.SetValue(0, 0, 4);
        Is("stopped: no history", false, Parts(book.ToArray()).Exists(p => p.Contains("revisions", StringComparison.Ordinal)));
    }

    // ---------------------------------------------------------------- damaged and hostile histories

    static byte[] With(byte[] file, string part, string text)
    {
        using var buffer = new MemoryStream();
        buffer.Write(file);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry(part)?.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part).Open());
            writer.Write(text);
        }
        return buffer.ToArray();
    }

    void Hostile()
    {
        byte[] file;
        using (var book = New())
        {
            book.Share();
            book.Sheets[0].SetValue(0, 0, 2);
            file = book.ToArray();
        }
        const string Log = "xl/revisions/revisionLog2.xml", Headers = "xl/revisions/revisionHeaders.xml";
        const string Begin = "<revisions xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">", End = "</revisions>";

        // Reads the history, reviews it and saves the workbook: any answer is right that comes soon and is no other failure.
        void Take(string what, byte[] damaged, bool large = false)
        {
            foreach (var (does, step) in new (string, Action<Workbook>)[]
            {
                ("rejected", b => b.RejectChanges()), ("listed", b => b.TrackedChanges()), ("listed in part", b => b.TrackedChanges(new TrackedChangeFilter { Sheet = b.Sheets[0], Ranges = [RangeRef.Parse("A1:C9")] })),
                ("accepted", b => b.AcceptChanges()), ("saved", b => { b.Sheets[0].SetValue(3, 3, 7); b.ToArray(); }), ("stopped", b => b.StopSharing()),
            }.Take(large ? 1 : 6))
            {
                var clock = System.Diagnostics.Stopwatch.StartNew();
                string? failure = null;
                try
                {
                    using var book = Workbook.Open(damaged);
                    step(book);
                }
                catch (Exception e) when (e is InvalidDataException or InvalidOperationException or FormatException) { }
                catch (Exception e) { failure = e.ToString(); }
                Is($"{what}, {does}", null, failure);
                Is($"{what}, {does}: in time", "", clock.Elapsed < TimeSpan.FromSeconds(30) ? "" : $"{clock.Elapsed.TotalSeconds:0} s");
            }
        }
        Take("no log", With(file, Log, ""));
        Take("a log that is no XML", With(file, Log, "<revisions"));
        Take("another element", With(file, Log, "<x/>"));
        Take("headers that are no XML", With(file, Headers, "<headers"));
        Take("empty headers", With(file, Headers, "<headers xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>"));
        foreach (var record in new[]
        {
            "<rcc/>", "<rcc rId=\"1\" sId=\"1\"/>", "<rcc rId=\"1\" sId=\"9\"><nc r=\"A1\"><v>1</v></nc></rcc>", "<rcc rId=\"-1\" sId=\"-1\"><nc r=\"XFE1\"/></rcc>", "<rcc rId=\"99999999999\" sId=\"1\"><nc r=\"A1\" t=\"e\"><v>x</v></nc></rcc>",
            "<rcc rId=\"1\" sId=\"1\"><nc r=\"A1\" t=\"s\"><v>99</v></nc></rcc>", "<rcc rId=\"1\" sId=\"1\"><nc r=\"A1\"><f>((((</f></nc></rcc>", "<rcc rId=\"1\" sId=\"1\"><nc r=\"A1\"><f t=\"array\" ref=\"A1:XFD1048576\">A1:A3</f></nc></rcc>",
            "<rcc rId=\"1\" sId=\"1\" odxf=\"1\"><oc r=\"A1\"><v>1</v></oc><nc r=\"A1\"/><odxf><numFmt numFmtId=\"x\"/></odxf></rcc>",
            "<rrc rId=\"1\" sId=\"1\" ref=\"A1:XFD1048576\" action=\"insertRow\"/>", "<rrc rId=\"1\" sId=\"1\" ref=\"A1:XFD1048576\" action=\"deleteRow\"/>", "<rrc rId=\"1\" sId=\"1\" ref=\"C3\" action=\"insertCol\"/>", "<rrc rId=\"1\" sId=\"1\" ref=\"A1:A2\" action=\"other\"/>",
            "<rrc rId=\"1\" sId=\"1\" ref=\"A5:XFD5\" action=\"deleteRow\"><undo index=\"-7\" exp=\"ref\" dr=\"A5\" r=\"XFD1048576\" sId=\"1\"/><undo index=\"0\" exp=\"area\" dr=\"$A$5:$A$9\" dn=\"Nobody\"/><undo/><rfmt sheetId=\"1\" sqref=\"A1:XFD1048576\"><dxf><font><b/></font></dxf></rfmt><rcc rId=\"0\" sId=\"1\"><nc r=\"C5\"><v>1</v></nc></rcc></rrc>",
            "<rm rId=\"1\" sheetId=\"1\" source=\"A1:XFD1048576\" destination=\"B2\"/>", "<rm rId=\"1\" sheetId=\"1\" source=\"A1\" destination=\"XFD1048576\" sourceSheetId=\"9\"/>", "<rm rId=\"1\" sheetId=\"1\" source=\"A1:C3\" destination=\"B2:Z99\"/>", "<rm/>",
            "<ris rId=\"1\" sheetId=\"7\" name=\"\"/>", "<rsnm rId=\"1\" sheetId=\"1\" oldName=\"[\" newName=\"]\"/>", "<rsnm rId=\"1\" sheetId=\"1\" oldName=\"[a]More\" newName=\"[a]Data\"/>", "<rsnm rId=\"1\" sheetId=\"1\"/>",
            "<rdn rId=\"1\" name=\"\"/>", "<rdn rId=\"1\" name=\"A1\"><oldFormula>((</oldFormula></rdn>", "<rdn rId=\"1\" localSheetId=\"5\" name=\"N\"><oldFormula>1</oldFormula></rdn>", "<rcft rId=\"1\"/>", "<rfmt sqref=\"x\"/>", "<rcmt cell=\"\"/>", "<unknown/>",
        })
            Take("a record: " + record[..Math.Min(60, record.Length)], With(file, Log, Begin + record + End));

        // Histories made to keep the engine busy: they are read as far as that can be done soon, and rejected wholly or not at all.
        static string Many(int count, Func<int, string> record) => string.Concat(Enumerable.Range(1, count).Select(record));
        Take("many rows put in", With(file, Log, Begin + Many(5_000, i => $"<rrc rId=\"{i}\" sId=\"1\" ref=\"A1:XFD1\" action=\"insertRow\"/>") + End), true);
        Take("many changes and many rows", With(file, Log, Begin + Many(20_000, i => $"<rcc rId=\"{i}\" sId=\"1\"><nc r=\"A{i}\"><f>A{i + 1}+B{i}</f></nc></rcc>") + Many(20_000, i => $"<rrc rId=\"{i + 20_000}\" sId=\"1\" ref=\"A1:XFD1\" action=\"insertRow\"/>") + End), true);
        Take("a cell changed often", With(file, Log, Begin + Many(20_000, i => $"<rcc rId=\"{i}\" sId=\"1\"><oc r=\"A1\"><v>{i - 1}</v></oc><nc r=\"A1\"><v>{i}</v></nc></rcc>") + End), true);
        Take("cells moved to and fro", With(file, Log, Begin + Many(20_000, i => $"<rm rId=\"{i}\" sheetId=\"1\" source=\"A{i % 7 + 1}:B99\" destination=\"C{i % 5 + 1}:D99\"/>") + End), true);
        Take("deep markup", With(file, Log, Begin + string.Concat(Enumerable.Repeat("<rrc>", 50_000)) + string.Concat(Enumerable.Repeat("</rrc>", 50_000)) + End));
        Take("a formula in a formula", With(file, Log, Begin + $"<rcc rId=\"1\" sId=\"1\"><nc r=\"A1\"><f>{new string('(', 20_000)}1{new string(')', 20_000)}</f></nc></rcc>" + End));
        Take("many headers", With(file, Headers, "<headers xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" + Many(50_000, i => string.Create(CultureInfo.InvariantCulture, $"<header r:id=\"rId2\" minRId=\"{i}\"/>")) + "</headers>"));
    }
}
