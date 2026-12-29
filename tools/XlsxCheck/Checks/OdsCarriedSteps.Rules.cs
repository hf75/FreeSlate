using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

// Conditional formats, pivot tables, lists of choices, early days, links, protected sheets and spread texts.
public sealed partial class OdsCarriedSteps
{
    /// <summary>A file with the text of one of its parts changed.</summary>
    static byte[] Changed(byte[] file, string part, params (string Old, string New)[] texts)
    {
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            var entry = package.GetEntry(part)!;
            string text;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                text = reader.ReadToEnd();
            foreach (var (old, fresh) in texts)
                text = text.Contains(old, StringComparison.Ordinal) ? text.Replace(old, fresh, StringComparison.Ordinal) : throw new InvalidOperationException($"{part} does not hold {old}.");
            entry.Delete();
            using var writer = new StreamWriter(package.CreateEntry(part).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        return stream.ToArray();
    }

    /// <summary>An element with what it says and holds, without the names' prefixes.</summary>
    static string Whole(XElement e) => e.Name.LocalName + string.Concat(e.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $" {a.Name.LocalName}={a.Value}")) + (e.HasElements ? $"<{string.Join(' ', e.Elements().Select(Whole))}>" : "");

    static string Whole(byte[] file, string part, string element) => string.Join(" | ", Part(file, part).Descendants().Where(e => e.Name.LocalName == element).Select(Whole));

    void Rules()
    {
        static string Icons(ConditionalRule? rule) => rule?.Icons is not { } icons ? "none"
            : $"{icons.Set}{(icons.Reverse ? " turned" : "")}{(icons.ShowValue ? "" : " alone")} {string.Join(' ', icons.Thresholds.Select(t => (t.Above ? ">" : ">=") + t.Kind + t.Value))} {string.Join(' ', icons.Picks.Select(p => $"{p.Set}/{p.Icon}"))}".TrimEnd();
        var rules = new[]
        {
            ConditionalRule.IconSet(new IconSetLook { Set = "3Flags", Reverse = true, Thresholds = [Threshold.Number(2), Threshold.Number(4) with { Above = true }] }),
            ConditionalRule.IconSet(new IconSetLook { Set = "3Arrows", Picks = [new IconPick("3Flags", 1), new IconPick(null, 0), new IconPick("3Arrows", 3)], ShowValue = false, Thresholds = [Threshold.Percent(33), Threshold.Percent(67)] }),
        };
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            for (var i = 0; i < 5; i++)
                sheet.SetValue(i, 0, (double)(i + 1));
            foreach (var rule in rules)
                sheet.AddConditionalFormat("A1:A5", rule);
            var file = Saved(book);
            Is("icons in a file", "icon-set icon-set-type=3Flags custom=true<custom-iconset custom-iconset-name=3Flags custom-iconset-index=2 custom-iconset custom-iconset-name=3Flags custom-iconset-index=1 custom-iconset custom-iconset-name=3Flags custom-iconset-index=0"
                + " formatting-entry value=0 type=percent formatting-entry value=2 type=number formatting-entry value=4 type=number greater_equal=false>"
                + " | icon-set icon-set-type=3Arrows custom=true<custom-iconset custom-iconset-name=3Flags custom-iconset-index=0 custom-iconset custom-iconset-name=3Arrows custom-iconset-index=-1 custom-iconset custom-iconset-name=3Arrows custom-iconset-index=2"
                + " formatting-entry value=0 type=percent show-value=false formatting-entry value=33 type=percent formatting-entry value=67 type=percent>", Whole(file, "content.xml", "icon-set"));
            using var again = Workbook.Open(file);
            Is("icons read again", string.Join("; ", rules.Select(Icons)), string.Join("; ", again.Sheets[0].ConditionalRules.Select(f => Icons(f.Rule))));
        }
        // A text a cell holds, a limit a cell holds, a rule with an empty second formula, and a fill that names no color.
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            foreach (var (cell, text) in new[] { ("A1", "tea"), ("A2", "coffee"), ("B1", "te") })
                sheet[cell] = text;
            sheet["C1"] = 1;
            sheet["C2"] = 3;
            sheet["D1"] = 2;
            var bold = new FormatChange { Bold = true };
            sheet.AddConditionalFormat("A1:A2", ConditionalRule.BeginsWith("=$B$1") with { Look = bold });
            sheet.AddConditionalFormat("A1:A2", ConditionalRule.Contains("=$B$1") with { Look = new FormatChange { Strike = true } });
            sheet.AddConditionalFormat("C1:C2", ConditionalRule.Formula("=C1>2") with { Look = new FormatChange { Fill = new CellFill { Pattern = FillPattern.Solid }, Bold = true } });
            sheet.AddConditionalFormat("C1:C2", ConditionalRule.IconSet(new IconSetLook { Set = "3Signs", Thresholds = [Threshold.Formula("=$D$1"), Threshold.Number(9)] }));
            var whole = Changed(book.ToArray(WorkbookFormat.OpenXml), "xl/worksheets/sheet1.xml", ("<formula>C1&gt;2</formula>", "<formula>C1&gt;2</formula><formula/>"), ("type=\"formula\"", "type=\"num\""));
            using var other = Workbook.Open(whole);
            static string Bold(Workbook book) => string.Join(' ', new[] { (0, 0), (1, 0), (0, 2), (1, 2) }.Select(p => book.Sheets[0].DisplayFormat(p.Item1, p.Item2).Font).Select(f => (f.Bold ? "b" : "-") + (f.Strike ? "s" : "-")));
            var file = Saved(other);
            Is("rules by what a cell holds", "begins-with([.$B$1]) | contains-text([.$B$1]) | formula-is([.C1]>2)", string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "condition").Select(e => Of(e, "value"))));
            Is("limits by what a cell holds", "icon-set icon-set-type=3Signs<formatting-entry value=0 type=percent formatting-entry value==[.$D$1] type=formula formatting-entry value=9 type=number>", Whole(file, "content.xml", "icon-set"));
            Is("a fill without a color", "- - -", string.Join(' ', Part(file, "styles.xml").Descendants().Where(e => e.Name.LocalName == "style" && Of(e, "name")!.StartsWith("cf", StringComparison.Ordinal)).Select(s => Of(s.Elements().FirstOrDefault(e => e.Name.LocalName == "table-cell-properties"), "background-color") ?? "-")));
            using var again = Workbook.Open(file);
            Is("the cells such rules hold for", "bs -- -- b-", Bold(other));
            Is("the same read again", Bold(other), Bold(again));
        }
    }

    /// <summary>The signs to open and close lines of a pivot table: LibreOffice shows none where its word is missing.</summary>
    void Signs()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        var cells = new object[] { "Who", "What", "Much", "Ann", "tea", 3.0, "Ben", "milk", 4.0 };
        for (var i = 0; i < cells.Length; i++)
            sheet.SetValue(i / 3, i % 3, cells[i] is string text ? text : (double)cells[i]);
        var table = book.AddSheet("Report").AddPivotTable("A3", "Data!A1:C3");
        table.AddRowField("Who");
        table.AddRowField("What");
        table.AddDataField("Much");
        static string Told(byte[] file) => string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName is "data-pilot-table" or "data-pilot-field").Select(e => Of(e, e.Name.LocalName == "data-pilot-table" ? "show-drill-down-buttons" : "function") ?? "-"));
        static bool Shows(byte[] file)
        {
            using var book = Workbook.Open(file);
            return book.PivotTables.First().ShowButtons;
        }
        var file = Saved(book);
        Is("signs and what fields reckon", ("true auto auto sum", true), (Told(file), Shows(file)));
        table.ShowButtons = false;
        Is("no signs", ("false auto auto sum", false), (Told(Saved(book)), Shows(Saved(book))));
        // The same without the word: ours has the signs, one of LibreOffice none, until they are switched on in it.
        var without = Changed(file, "content.xml", (" loext:show-drill-down-buttons=\"true\"", ""));
        Is("our own file without the word", true, Shows(without));
        var theirs = Changed(without, "meta.xml", ("<meta:generator>FreeSlate", "<meta:generator>LibreOffice/26.8"));
        Is("a file of LibreOffice without it", false, Shows(theirs));
        // A column of the source has lost its header: LibreOffice calls it by its letters.
        foreach (var (called, way, wanted) in new[] { ("Spalte B", "row", "Who, Spalte B, Much: Who Spalte B"), ("Nothing", "hidden", "Who, Column B, Much: Who") })
        {
            using var lost = Workbook.Open(Changed(theirs, "content.xml", ("<text:p>What</text:p>", "<text:p/>"), ("table:source-field-name=\"What\" table:orientation=\"row\"", $"table:source-field-name=\"{called}\" table:orientation=\"{way}\"")));
            Is("a source without a header, " + called, wanted, lost.PivotTables.FirstOrDefault() is not { } read ? "none" : string.Join(", ", read.Cache.Fields.Select(f => f.Name)) + ": " + string.Join(' ', read.RowFields.Select(f => f.SourceName)));
        }
        using var other = Workbook.Open(theirs);
        other.PivotTables.First().ShowButtons = true;
        Is("switched on in place", ("true auto auto sum", true), (Told(Saved(other)), Shows(Saved(other))));
    }

    /// <summary>Lists to choose from whose entries hold commas: Excel keeps them in an extension, OpenDocument in quotes.</summary>
    void Entries()
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        sheet.SetValidation("A1", DataValidation.List("1", "2,3", "say \"4\""));
        sheet.SetValidation("A2", DataValidation.List("yes", "no"));
        static string Listed(Workbook book) => string.Join(" / ", new[] { 0, 1 }.Select(r => string.Join('|', (book.Sheets[0].Choices(r, 0) ?? []).Select(c => c.Text)))) + $" {book.Sheets[0].Accepts(0, 0, "2,3")} {book.Sheets[0].Accepts(0, 0, "3")}";
        const string wanted = "1|2,3|say \"4\" / yes|no True False";
        Is("entries with commas", wanted, Listed(book));
        var excel = book.ToArray(WorkbookFormat.OpenXml);
        Is("as Excel has them", "1,\"2,3\",\"say \"\"4\"\"\"", string.Join(" | ", Part(excel, "xl/worksheets/sheet1.xml").Descendants().Where(e => e.Name.LocalName == "list").Select(e => e.Value)));
        Is("in LibreOffice's words", "of:cell-content-is-in-list(\"1\";\"2,3\";\"say \"\"4\"\"\") | of:cell-content-is-in-list(\"yes\";\"no\")", string.Join(" | ", Part(Saved(book), "content.xml").Descendants().Where(e => e.Name.LocalName == "content-validation").Select(e => Of(e, "condition"))));
        foreach (var (name, file) in new[] { ("an .xlsx", excel), ("an .ods", Saved(book)), ("an .xls", book.ToArray(WorkbookFormat.Excel97)), ("an .xlsb", book.ToArray(WorkbookFormat.Binary)) })
        {
            using var again = Workbook.Open(file);
            Is("the entries of " + name, wanted, Listed(again));
        }
    }

    /// <summary>A text that stands while its shape is turned: a file counts its turn against the clock (measured with LibreOffice), and its box lies across the shape.</summary>
    void Standing()
    {
        using var book = Workbook.Create("S");
        book.Sheets[0].AddShape("rect", 100, 100, 30, 120, "up").Rotation = 90;
        static string Body(byte[] ods)
        {
            using var book = Workbook.Open(ods);
            var body = Part(book.ToArray(WorkbookFormat.OpenXml), "xl/drawings/drawing1.xml").Descendants().First(e => e.Name.LocalName == "bodyPr");
            return $"{Of(body, "upright") ?? "-"} {Of(body, "rot") ?? "-"}";
        }
        static string Told(byte[] file) => string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "enhanced-geometry").Select(e => $"{Of(e, "text-areas")} / {Of(e, "text-rotate-angle") ?? "-"}"));
        Is("a text turned with its shape", ("0 0 30000 120000 / -", "- -"), (Told(Saved(book)), Body(Saved(book))));
        using var other = Workbook.Open(Changed(book.ToArray(WorkbookFormat.OpenXml), "xl/drawings/drawing1.xml", ("<a:bodyPr", "<a:bodyPr upright=\"1\"")));
        var file = Saved(other);
        Is("a text that stands", ("-45000 45000 75000 75000 / 90", "1 -"), (Told(file), Body(file)));
        Is("a text turned against its shape", "- -5400000", Body(Changed(file, "content.xml", ("upright=\"1\"", "upright=\"0\""))).Replace("0 -", "- -", StringComparison.Ordinal));

        // The turn of a text goes with the mirrors of its shape in a workbook, and never does in an OpenDocument file (measured with LibreOffice).
        foreach (var (mirrors, wanted) in new[] { ("", "-45"), (" flipH=\"1\"", "45"), (" flipV=\"1\"", "45"), (" flipH=\"1\" flipV=\"1\"", "-45") })
        {
            using var plain = Workbook.Create("S");
            plain.Sheets[0].AddShape("rtTriangle", 100, 100, 90, 60, "turned");
            using var turned = Workbook.Open(Changed(plain.ToArray(WorkbookFormat.OpenXml), "xl/drawings/drawing1.xml", ("<a:bodyPr", "<a:bodyPr rot=\"2700000\""), ("<a:xfrm", $"<a:xfrm{mirrors}")));
            var made = Saved(turned);
            Is($"a turned text in a shape with the mirrors{mirrors}", (wanted, "- 2700000"), (Told(made).Split(" / ")[1], Body(made)));
        }
        const string Look = "<style:style style:name=\"g\" style:family=\"graphic\"><style:graphic-properties draw:auto-grow-height=\"false\"/></style:style>";
        foreach (var (mirrors, wanted) in new[] { ("", -90), (" draw:mirror-horizontal=\"true\"", 90), (" draw:mirror-vertical=\"true\"", 90), (" draw:mirror-horizontal=\"true\" draw:mirror-vertical=\"true\"", -90) })
        {
            var shape = "<table:shapes><draw:custom-shape draw:name=\"One\" draw:style-name=\"g\" svg:x=\"10pt\" svg:y=\"50pt\" svg:width=\"90pt\" svg:height=\"60pt\"><text:p>a</text:p>"
                + $"<draw:enhanced-geometry svg:viewBox=\"0 0 100 100\"{mirrors} draw:text-rotate-angle=\"90\" draw:type=\"non-primitive\" draw:enhanced-path=\"M 0 0 L 100 0 100 70 0 100 Z N\"/></draw:custom-shape></table:shapes>";
            Is($"a turned text of LibreOffice's in a shape with the mirrors{mirrors}", $"- {wanted * 60000}", Body(Book(Row(Number(1)), Look, columns: shape + Columns(1, "Default"))));
        }
    }

    /// <summary>A filter by groups of dates: the days it keeps, by which LibreOffice finds the cells, and the texts they show, by which Excel does.</summary>
    void Kept()
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        sheet["A1"] = "Day";
        var days = new[] { new DateTime(2017, 12, 1), new DateTime(2017, 12, 29), new DateTime(2018, 1, 4), new DateTime(2018, 1, 9) };
        for (var i = 0; i < days.Length; i++)
            sheet.SetValue(i + 1, 0, (days[i] - new DateTime(1899, 12, 30)).TotalDays);
        sheet.Format("A2:A5", new FormatChange { NumberFormat = "mmm yyyy" });
        sheet.AutoFilter("A1:A5", 1, ColumnFilter.Equal([], false, [new DateGroup(DateGrouping.Month, days[0]), new DateGroup(DateGrouping.Day, days[2])]));
        static string Told(Workbook book) => string.Join(' ', Enumerable.Range(1, 4).Select(r => book.Sheets[0].IsRowHidden(r) ? "-" : book.Sheets[0].Text(r, 0))) + " / "
            + string.Join(' ', book.Sheets[0].FilterOf(1)!.Dates.Select(d => $"{d.Grouping} {d.Date:yyyy-MM-dd}")) + " / " + string.Join(' ', book.Sheets[0].FilterOf(1)!.Values);
        var file = Saved(book);
        // January is shown by a day that is not kept, too: that text is not said.
        Is("a filter by days", "filter-condition field-number=0 value=2017-12-01 operator==<filter-set-item value=2017-12-01 filter-set-item value=2017-12-29 filter-set-item value=2018-01-04 filter-set-item value=Dec 2017>", Whole(file, "content.xml", "filter-condition"));
        using var again = Workbook.Open(file);
        again.Sheets[0].ApplyFilter();
        Is("a filter by days read again", "Dec 2017 Dec 2017 Jan 2018 - / Day 2018-01-04 Day 2017-12-01 Day 2017-12-29 / ", Told(again));
    }

    /// <summary>The first sixty days of 1900, which Excel and LibreOffice count one day apart: as numbers they are the same in both.</summary>
    void Days()
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        var numbers = new[] { 0.5, 1, 59.25, 60, 61, 45000 };
        for (var i = 0; i < numbers.Length; i++)
            sheet.SetValue(i, 0, numbers[i]);
        sheet.Format("A1:A6", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        var file = Saved(book);
        Is("early days", "time float float float date date", string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "table-cell").Select(e => Of(e, "value-type")).OfType<string>()));
        using var again = Workbook.Open(file);
        Is("early days read again", string.Join(' ', numbers.Select((n, i) => $"{n} {sheet.Text(i, 0)}")), string.Join(' ', numbers.Select((_, i) => $"{again.Sheets[0][i, 0].Number} {again.Sheets[0].Text(i, 0)}")));
    }

    /// <summary>Where links lead, in the words Excel and LibreOffice both follow.</summary>
    void Links()
    {
        using var book = Workbook.Create("S");
        book.AddSheet("Two words");
        var sheet = book.Sheets[0];
        var given = new (string? Address, string? Place, string Said)[]
        {
            (null, "'Two words'!$B$2:$C$5", "#'Two words'.B2:C5"), (null, "B7", "#S.B7"), (null, "S!C:D", "#S.C:D"), (null, "Two", "#Two"),
            (@"\\server\share\a b.xlsx", null, "file://server/share/a%20b.xlsx"), (@"file:///\\server\share\a.xlsx", null, "file://server/share/a.xlsx"),
            (@"file:///C:\a\b.xlsx", null, "file:///C:/a/b.xlsx"), ("b.xlsx", "Sheet1!A1:B2", "../b.xlsx#Sheet1!A1:B2"), ("https://example.org/a#b", null, "https://example.org/a#b"),
        };
        for (var i = 0; i < given.Length; i++)
        {
            if (given[i].Address is { } address)
                sheet.SetHyperlink($"A{i + 1}", address, "x", given[i].Place);
            else
                sheet.SetHyperlinkToPlace($"A{i + 1}", given[i].Place!, "x");
        }
        var file = Saved(book);
        Is("where links lead", string.Join(" | ", given.Select(g => g.Said)), string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "a").Select(e => Of(e, "href"))));
        using var again = Workbook.Open(file);
        Is("links read again", "'Two words'!B2:C5 | S!B7 | S!C:D | Two | file://server/share/a%20b.xlsx | file://server/share/a.xlsx | file:///C:/a/b.xlsx | b.xlsx#Sheet1!A1:B2 | https://example.org/a#b",
            string.Join(" | ", again.Sheets[0].Hyperlinks.OrderBy(h => h.Range.Row).Select(h => h.Address + (h.Address != null && h.Location != null ? "#" : "") + h.Location)));
    }

    /// <summary>What a protected sheet still allows, in LibreOffice's words and our own.</summary>
    void Locked()
    {
        static string Told(byte[] file) => string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "table").Select(t => (Of(t, "protected") ?? "-") + " " + string.Concat(t.Elements().Where(e => e.Name.LocalName == "table-protection").Select(Whole))));
        using (var book = Workbook.Create("S"))
        {
            book.Sheets[0].Protect(allow: SheetAllowances.SelectUnlockedCells | SheetAllowances.InsertRows | SheetAllowances.AutoFilter | SheetAllowances.Sort);
            book.AddSheet("T").Protect(allow: SheetAllowances.None);
            book.AddSheet("U").Protect();
            book.AddSheet("V");
            var file = Saved(book);
            Is("what is allowed", "true table-protection select-unprotected-cells=true insert-rows=true use-autofilter=true sort=true | true table-protection | true table-protection select-protected-cells=true select-unprotected-cells=true | - ", Told(file));
            using var again = Workbook.Open(file);
            Is("what is allowed, read again", string.Join("; ", book.Sheets.Select(s => $"{s.IsProtected} {s.Allowances}")), string.Join("; ", again.Sheets.Select(s => $"{s.IsProtected} {s.Allowances}")));
        }
        // A file of LibreOffice whose sheet is allowed more, and one opened again.
        var given = Changed(Book(Row(Cell("a")), columns: "<loext:table-protection loext:select-unprotected-cells=\"true\"/><table:table-column/>"), "content.xml", ("<table:table table:name=\"S\">", "<table:table table:name=\"S\" table:protected=\"true\">"));
        using (var book = Workbook.Open(given))
        {
            var sheet = book.Sheets[0];
            Is("a protected sheet of LibreOffice", (true, SheetAllowances.SelectUnlockedCells), (sheet.IsProtected, sheet.Allowances));
            sheet.Unprotect();
            sheet["B1"] = 1;
            Is("no longer protected in place", "- ", Told(Saved(book)));
            sheet.Protect(allow: SheetAllowances.SelectUnlockedCells | SheetAllowances.DeleteRows);
            book.AddSheet("New").Protect();
            Is("allowed more in place", "true table-protection select-unprotected-cells=true delete-rows=true | true table-protection select-protected-cells=true select-unprotected-cells=true", Told(Saved(book)));
        }
    }

    /// <summary>Texts spread from edge to edge, the last line as well.</summary>
    void Spread()
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        var given = new[] { HorizontalAlignment.Justify, HorizontalAlignment.Distributed };
        for (var i = 0; i < given.Length; i++)
        {
            sheet.SetValue(0, i, "some words");
            sheet.Format(new RangeRef(0, i, 0, i), new FormatChange { Horizontal = given[i] });
        }
        var file = Saved(book);
        Is("spread texts", "justify auto | justify distribute", string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "paragraph-properties").Select(e => $"{Of(e, "text-align")} {Of(e, "text-justify")}")));
        using var again = Workbook.Open(file);
        Is("spread texts read again", string.Join(' ', given), string.Join(' ', given.Select((_, i) => again.Sheets[0].Style(0, i).Alignment.Horizontal)));
        var styles = "<style:style style:name=\"a\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:vertical-align=\"justify\" loext:vertical-justify=\"auto\"/></style:style>"
            + "<style:style style:name=\"b\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:vertical-align=\"justify\" loext:vertical-justify=\"distribute\"/></style:style>";
        using var other = Workbook.Open(Book(Row(Cell("x", "a"), Cell("x", "b"), Cell("x")), styles));
        Is("lines spread from top to bottom", "Justify Distributed Bottom", string.Join(' ', Enumerable.Range(0, 3).Select(c => other.Sheets[0].Style(0, c).Alignment.Vertical)));
    }
}
