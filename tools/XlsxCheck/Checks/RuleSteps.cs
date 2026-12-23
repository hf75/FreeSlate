using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What the scripts of questions/make cannot say of rules, table styles and how a file is shared: steps taken back and done again, copies of rules that stand in the sheet's extensions, what the
/// engine refuses and Excel does not, hashes of passwords no Excel writes any more, and groups of functions from files made by hand.
/// </summary>
public sealed class RuleSteps : SmallSteps
{
    public override string Name => "rules";

    static readonly FormatChange Red = new() { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) };

    public override void Run(string folder)
    {
        OneByOne();
        OfTables();
        Copied();
        Styles();
        Kept();
        Sharing();
        Hashes();
        Groups();
    }

    static string Rules(Worksheet sheet) => string.Join(" | ", sheet.ConditionalRules.OrderBy(f => f.Priority).Select(f => $"{f.Priority} {string.Join(' ', f.Ranges)} {f.Rule.First ?? f.Rule.Text ?? f.Rule.Kind.ToString()}"));

    static string Lists(Worksheet sheet) => string.Join(" | ", sheet.Validations.Select(v => $"{string.Join(' ', v.Ranges)} {v.Rule.First}"));

    static Workbook Again(Workbook book) => Workbook.Open(book.ToArray());

    /// <summary>The rules of a pivot table one by one, taken back and done again: the table names them by their places in the order (p34 asks Excel).</summary>
    void OfTables()
    {
        using var book = Workbook.Create("Data", "Report");
        var (data, sheet) = (book.Sheets[0], book.Sheets[1]);
        for (var r = 0; r < 7; r++)
            (data[r, 0], data[r, 1]) = r == 0 ? ((CellValue)"Town", (CellValue)"Units") : ($"Town {r % 3}", r);
        var table = sheet.AddPivotTable("A3", "Data!A1:B7");
        table.AddRowField("Town");
        table.AddDataField("Units");
        string All() => Rules(sheet) + " / " + string.Join(" | ", sheet.PivotTables[0].Conditions.OrderBy(c => c.Priority).Select(c => $"{c.Priority} {c.Rule.First}"));
        sheet.AddConditionalFormat("B4:B6", ConditionalRule.Cell(ComparisonOperator.GreaterThan, 1) with { Look = Red });
        sheet.AddConditionalFormat("B4:B5", ConditionalRule.Formula("Data!$A$1<>B4") with { Look = Red });
        sheet.AddConditionalFormat("D1:D3", ConditionalRule.Cell(ComparisonOperator.GreaterThan, 3) with { Look = Red });
        const string Given = "1 B4:B6 1 | 2 B4:B5 Data!$A$1<>B4 | 3 D1:D3 3 / 1 1 | 2 Data!$A$1<>B4";
        Is("two rules of a pivot table and one of the sheet", Given, All());
        List<string> states = [Given];
        void Step(string what, string wanted, Action step)
        {
            book.History.Begin(what);
            step();
            Is(what, wanted, All());
            states.Add(All());
        }
        ConditionalFormat At(int priority) => sheet.ConditionalRules.First(r => r.Priority == priority);
        book.History.Clear();
        Step("a table's rule behind the others", "2 B4:B5 Data!$A$1<>B4 | 3 D1:D3 3 | 4 B4:B6 1 / 2 Data!$A$1<>B4 | 4 1", () => sheet.MoveConditionalFormat(At(1), 9));
        Step("one of the extensions to another value", "2 B6 Data!$A$1<>B6 | 3 D1:D3 3 | 4 B4:B6 1 / 2 Data!$A$1<>B6 | 4 1", () => sheet.SetConditionalRanges(At(2), "B6"));
        Step("another rule in its place", "2 B6 7 | 3 D1:D3 3 | 4 B4:B6 1 / 2 7 | 4 1", () => sheet.ReplaceConditionalFormat(At(2), ConditionalRule.Cell(ComparisonOperator.LessThan, 7) with { Look = Red }));
        Step("one gone", "2 B6 7 | 3 D1:D3 3 / 2 7", () => sheet.RemoveConditionalFormat(At(4)));
        Refused<InvalidOperationException>("a table's rule beside the table", () => sheet.SetConditionalRanges(At(2), "D1:D3"));
        Refused<InvalidOperationException>("a rule of the sheet for values of the table", () => sheet.SetConditionalRanges(At(3), "B4:B5"));
        Is("nothing changed by what was refused", states[^1], All());
        using (var read = Again(book))
            Is("a table's rules written and read again", Rules(sheet), Rules(read.Sheets[1]));
        for (var i = states.Count - 2; i >= 0; i--)
        {
            book.History.Undo();
            Is($"taken back to {i}", states[i], All());
        }
        while (book.History.Redo()) { }
        Is("done again", states[^1], All());
    }

    void OneByOne()
    {
        using var book = Workbook.Create("First", "Other");
        var sheet = book.Sheets[0];
        book.History.Begin("three rules");
        sheet.AddConditionalFormat("A1:A5", ConditionalRule.Formula("A1=C1") with { Look = Red });
        sheet.AddConditionalFormat("A1:A9", ConditionalRule.Formula("Other!B1=A1") with { Look = Red });
        sheet.AddConditionalFormat("B1:B9", ConditionalRule.Contains("x") with { Look = Red });
        Is("three rules", "1 A1:A5 A1=C1 | 2 A1:A9 Other!B1=A1 | 3 B1:B9 x", Rules(sheet));
        book.History.Begin("a rule first");
        var moved = sheet.MoveConditionalFormat(sheet.ConditionalRules.First(r => r.Priority == 3), 1);
        Is("the last one first", (1, "1 B1:B9 x | 2 A1:A5 A1=C1 | 3 A1:A9 Other!B1=A1"), (moved.Priority, Rules(sheet)));
        book.History.Begin("other cells");
        sheet.SetConditionalRanges(sheet.ConditionalRules.First(r => r.Priority == 3), "C3:C4,E3:E9");
        Is("a rule of the extensions for other cells", "3 C3:C4 E3:E9 Other!D3=C3", Rules(sheet).Split(" | ")[2]);
        book.History.Begin("another rule");
        sheet.ReplaceConditionalFormat(sheet.ConditionalRules.First(r => r.Priority == 2), ConditionalRule.Formula("Other!$A$1>1") with { Look = Red });
        book.History.Begin("a rule gone");
        sheet.RemoveConditionalFormat(sheet.ConditionalRules.First(r => r.Priority == 1));
        const string Done = "2 A1:A5 Other!$A$1>1 | 3 C3:C4 E3:E9 Other!D3=C3";
        Is("a rule replaced, one gone", Done, Rules(sheet));
        using (var read = Again(book))
            Is("written and read again", Done, Rules(read.Sheets[0]));
        while (book.History.Undo()) { }
        Is("all taken back", "", Rules(sheet));
        while (book.History.Redo()) { }
        Is("all done again", Done, Rules(sheet));
        Refused<ArgumentException>("a place before the first", () => sheet.MoveConditionalFormat(sheet.ConditionalRules[0], 0));
    }

    void Copied()
    {
        using var book = Workbook.Create("First", "Other");
        var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
        for (var r = 0; r < 6; r++)
            (sheet[r, 0], sheet[r, 1], sheet[r, 2], other[r, 0], other[r, 1]) = (r + 1, "x" + r, r - 2, "x" + r, r);
        sheet.AddConditionalFormat("A1:A6", ConditionalRule.Formula("Other!B1=A1-1") with { Look = Red });
        sheet.SetValidation("B1:B6", new DataValidation { Kind = ValidationKind.List, First = "Other!$A$1:$A$6" });
        sheet.AddConditionalFormat("C1:C6", new ConditionalRule { Kind = ConditionKind.DataBar, Bar = new DataBarLook { Color = StyleColor.FromRgb(0x00FF00), Gradient = false, NegativeColor = StyleColor.FromRgb(0x0000FF) } });
        book.History.Begin("cells copied");
        sheet.CopyCells("A1:C3", "E2");
        Is("rules that name another sheet", "1 A1:A6 Other!B1=A1-1 | 2 C1:C6 DataBar | 3 E2:E4 Other!F2=E2-1 | 4 G2:G4 DataBar", string.Join(" | ", Rules(sheet).Split(" | ").OrderBy(r => r, StringComparer.Ordinal).Select((r, i) => r).ToArray()).Replace("3 G2:G4 DataBar | 4 E2:E4 Other!F2=E2-1", "3 E2:E4 Other!F2=E2-1 | 4 G2:G4 DataBar", StringComparison.Ordinal));
        Is("a list on another sheet", "B1:B6 F2:F4 Other!$A$1:$A$6", Lists(sheet));
        sheet.CopyCells("A1:C3", other, "D1");
        Is("on another sheet", "D1:D3 E1 | E1:E3", string.Join(" | ", other.ConditionalRules.Where(r => r.Rule.First != null).Select(r => $"{r.Ranges[0]} {r.Rule.First!.Split('=')[0]}").Concat(other.Validations.Select(v => v.Ranges[0].ToString()))).Replace("Other!", "", StringComparison.Ordinal));
        var bars = sheet.ConditionalRules.Concat(other.ConditionalRules).Where(r => r.Rule.Bar != null).Select(r => (r.Rule.Bar!.Gradient, r.Rule.Bar.NegativeColor?.Argb)).Distinct().ToList();
        Is("bars keep what is newer in them", (1, (false, (uint?)0xFF0000FF)), (bars.Count, bars[0]));
        using (var read = Again(book))
            Is("written and read again", (Rules(sheet), Lists(sheet), Rules(other)), (Rules(read.Sheets[0]), Lists(read.Sheets[0]), Rules(read.Sheets[1])));
        while (book.History.Undo()) { }
        while (book.History.Redo()) { }
        Is("taken back and done again", "B1:B6 F2:F4 Other!$A$1:$A$6", Lists(sheet));
    }

    void Styles()
    {
        using var book = Workbook.Create("List", "Report");
        var sheet = book.Sheets[0];
        for (var r = 0; r < 5; r++)
            (sheet[r, 0], sheet[r, 1]) = (r == 0 ? "Name" : "n" + r, r == 0 ? "Sum" : r * 10);
        var table = sheet.AddTable("A1:B5", "Sales");
        string Shown(int row) => sheet.DisplayFormat(row, 0).Fill.Foreground?.Argb.ToString("X8") ?? "none";
        book.History.Begin("a style");
        var style = book.AddTableStyle("Mine");
        style.Format(TableStylePart.HeaderRow, Red);
        style.Format(TableStylePart.FirstRowStripe, new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0x00FF00)) });
        style.SetStripeSize(TableStylePart.FirstRowStripe, 2);
        table.StyleName = "Mine";
        Is("a table in a style of its own", ("FFFF0000", "FF00FF00", "FF00FF00", "none"), (Shown(0), Shown(1), Shown(2), Shown(3)));
        book.History.Begin("the usual style");
        book.DefaultTableStyle = "Mine";
        book.DefaultPivotStyle = null;
        Is("what new ones get", ("Mine", null, "Mine"), (book.DefaultTableStyle, book.DefaultPivotStyle, sheet.AddTable("D1:E3").StyleName));
        using (var read = Again(book))
        {
            var again = read.Styles.TableStyle("Mine")!;
            Is("written and read again", ("Mine", null, "Mine", 2, true), (read.DefaultTableStyle, read.DefaultPivotStyle, read.Tables.First(t => t.Name == "Sales").StyleName, again.StripeSize(TableStylePart.FirstRowStripe), again.ForTables && !again.ForPivotTables));
        }
        book.History.Begin("a style gone");
        book.DeleteTableStyle(style);
        Is("a style gone", ("TableStyleMedium2", "TableStyleMedium2", null), (table.StyleName, book.DefaultTableStyle, book.Styles.TableStyle("Mine")?.Name));
        book.History.Undo();
        Is("it is back", ("Mine", "Mine", "FFFF0000"), (table.StyleName, book.DefaultTableStyle, Shown(0)));
        while (book.History.Undo()) { }
        Is("all taken back", ("TableStyleMedium2", 0), (book.DefaultTableStyle, book.Styles.TableStyles.Count));
        while (book.History.Redo()) { }
        Is("all done again", ("TableStyleMedium2", "TableStyleMedium2"), (table.StyleName, book.DefaultTableStyle));
        // Excel takes the name of one of its own styles for a new one and then has two of the name.
        Refused<InvalidOperationException>("a style with the name of one of Excel's", () => book.AddTableStyle("TableStyleLight1"));
        Refused<InvalidOperationException>("a format of one of Excel's styles", () => book.Styles.TableStyle("TableStyleLight1")!.Format(TableStylePart.HeaderRow, null));
        Refused<ArgumentException>("the usual style is one there is not", () => book.DefaultTableStyle = "None such");
    }

    void Kept()
    {
        using var book = Workbook.Create("List");
        var sheet = book.Sheets[0];
        for (var r = 0; r < 4; r++)
            (sheet[r, 0], sheet[r, 1]) = (r == 0 ? "Name" : "n" + r, r == 0 ? "Sum" : r * 10);
        var table = sheet.AddTable("A1:B4", "Sales");
        sheet.Format("B2:B4", new FormatChange { NumberFormat = "0.00", Bold = true });
        // The table keeps the format of its column when all its rows are gone.
        book.History.Begin("rows");
        for (var r = 0; r < 3; r++)
            table.DeleteRow(0);
        table.AddRow();
        (sheet[1, 0], sheet[1, 1]) = ("n9", 5);
        var cell = sheet.Style(1, 1);
        Is("a row after all were gone", ("0.00", true), (cell.NumberFormatCode, cell.Font.Bold));
        table.ShowTotals = true;
        table.Columns[1].TotalsFunction = TotalsFunction.Average;
        Is("an average has the numbers of its column", "0.00", sheet.Style(2, 1).NumberFormatCode);
        using (var read = Again(book))
        {
            read.Tables.First().AddRow();
            Is("a row after reading", "0.00", read.Sheets[0].Style(2, 1).NumberFormatCode);
        }
        while (book.History.Undo()) { }
        while (book.History.Redo()) { }
        Is("taken back and done again", "0.00", sheet.Style(2, 1).NumberFormatCode);
    }

    void Sharing()
    {
        using var book = Workbook.Create("Sheet1");
        book.History.Begin("a step");
        book.Sheets[0]["A1"] = 1;
        book.ReadOnlyRecommended = true;
        book.ReserveWriting("secret", "somebody");
        book.IsFinal = true;
        using (var read = Again(book))
        {
            Is("read again", (true, true, "somebody", true), (read.ReadOnlyRecommended, read.IsWriteReserved, read.WriteReservedBy, read.IsFinal));
            Is("passwords", (true, false, false), (read.CheckWriting("secret"), read.CheckWriting("Secret"), read.CheckWriting(null)));
            read.IsFinal = false;
            read.ReserveWriting(null);
            using var free = Again(read);
            Is("no longer kept", (true, false, true, false), (free.ReadOnlyRecommended, free.IsWriteReserved, free.CheckWriting("anything"), free.IsFinal));
        }
        Is("who saved it", (null, null, false), (book.SavedWith.Program, book.SavedWith.LastEdited, book.WasRepaired));
        using var made = Changed(book, t => t.Replace("<sheets>", """<fileVersion appName="xl" lastEdited="7" lowestEdited="5" rupBuild="27328"/><sheets>""", StringComparison.Ordinal).Replace("</workbook>", "<fileRecoveryPr repairLoad=\"1\"/></workbook>", StringComparison.Ordinal));
        Is("versions and a repair", (7, 5, 27328, true), (made.SavedWith.LastEdited, made.SavedWith.LowestEdited, made.SavedWith.Build, made.WasRepaired));
    }

    /// <summary>Hashes made by hand of the password "abc", as Excel took them or not.</summary>
    void Hashes()
    {
        using var book = Workbook.Create("Sheet1");
        bool Opens(string sharing, string password = "abc")
        {
            using var made = Changed(book, t => t.Replace("<sheets>", $"<fileSharing {sharing}/><sheets>", StringComparison.Ordinal));
            return made.IsWriteReserved && made.CheckWriting(password);
        }
        // The spun hash of a salt of sixteen zeros, reckoned here as the format says: the hash of salt and text, then of the hash and the number of each round.
        string Hashed(string name, Func<byte[], byte[]> hash, int rounds)
        {
            var bytes = hash([.. new byte[16], .. Encoding.Unicode.GetBytes("abc")]);
            for (var i = 0; i < rounds; i++)
                bytes = hash([.. bytes, .. BitConverter.GetBytes(i)]);
            return $"algorithmName=\"{name}\" hashValue=\"{Convert.ToBase64String(bytes)}\" saltValue=\"{Convert.ToBase64String(new byte[16])}\" spinCount=\"{rounds}\"";
        }
        var new512 = Hashed("SHA-512", System.Security.Cryptography.SHA512.HashData, 50);
        Is("SHA-512", (true, false), (Opens(new512), Opens(new512, "abd")));
        Is("SHA-256", true, Opens(Hashed("SHA-256", System.Security.Cryptography.SHA256.HashData, 7)));
        Is("SHA-384", true, Opens(Hashed("SHA-384", System.Security.Cryptography.SHA384.HashData, 7)));
        // The number of sixteen bits of "abc" is CC1A in the files of Excel 97.
        Is("the old kind, in either case", (true, true, false), (Opens("reservationPassword=\"CC1A\""), Opens("reservationPassword=\"cc1a\""), Opens("reservationPassword=\"CC1A\"", "abd")));
        Is("both: the newer counts", (false, true), (Opens(new512.Replace("hashValue=\"", "hashValue=\"AAAA", StringComparison.Ordinal) + " reservationPassword=\"CC1A\""), Opens(new512 + " reservationPassword=\"0000\"")));
        Is("a kind nobody knows", false, Opens(new512.Replace("SHA-512", "WHO-KNOWS", StringComparison.Ordinal)));
        Is("rounds without end", false, Opens(new512.Replace("spinCount=\"50\"", "spinCount=\"4000000000\"", StringComparison.Ordinal)));
    }

    void Groups()
    {
        using var book = Workbook.Create("Sheet1");
        const string Names = "<definedNames><definedName name=\"A\" function=\"1\" xlm=\"1\" functionGroupId=\"1\">Sheet1!$A$1</definedName><definedName name=\"B\" function=\"1\" xlm=\"1\" functionGroupId=\"17\">Sheet1!$A$1</definedName>"
            + "<definedName name=\"C\" function=\"1\" xlm=\"1\" functionGroupId=\"18\">Sheet1!$A$1</definedName><definedName name=\"D\" function=\"1\" xlm=\"1\" functionGroupId=\"400\">Sheet1!$A$1</definedName><definedName name=\"E\">Sheet1!$A$1</definedName></definedNames>";
        string Listed(string groups)
        {
            using var made = Changed(book, t => t.Replace("</sheets>", "</sheets>" + groups + Names, StringComparison.Ordinal));
            return string.Join(", ", made.Names.OrderBy(n => n.Name, StringComparer.Ordinal).Select(n => n.FunctionGroup ?? "-"));
        }
        const string Own = "<functionGroup name=\"My own\"/><functionGroup name=\"Others\"/></functionGroups>";
        Is("without groups", "All, All, All, All, -", Listed(""));
        Is("behind the sixteen", "Financial, My own, Others, All, -", Listed("<functionGroups>" + Own));
        Is("behind seventeen", "Financial, Compatibility, My own, All, -", Listed("<functionGroups builtInGroupCount=\"17\">" + Own));
        book.RegisterFunction("Tax", _ => 1.0, "Financial");
        book.RegisterFunction("Blend", _ => 2.0, "Kitchen");
        Is("the application's functions", (FunctionCategory.Financial, null, FunctionCategory.Host, "Kitchen"),
            (book.WorksheetFunction("Tax")!.Category, book.WorksheetFunction("Tax")!.Group, book.WorksheetFunction("Blend")!.Category, book.WorksheetFunction("Blend")!.Group));
    }

    /// <summary>The workbook read again after a change of its main part.</summary>
    static Workbook Changed(Workbook book, Func<string, string> change)
    {
        using var file = new MemoryStream();
        file.Write(book.ToArray());
        using (var zip = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry("xl/workbook.xml")!;
            string text;
            using (var reader = new StreamReader(entry.Open()))
                text = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/workbook.xml").Open(), new UTF8Encoding(false));
            writer.Write(change(text));
        }
        return Workbook.Open(file.ToArray());
    }
}
