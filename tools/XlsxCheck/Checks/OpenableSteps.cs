using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Signed;

namespace XlsxCheck.Checks;

/// <summary>
/// What Excel refuses a whole workbook for, though it is a small thing: a font without a name, a text of 32,768 characters, a link to Book[1].xls. The members refuse
/// such things or cut them, as Excel does, and where a workbook of another format is saved as .xlsx they are put right. All limits were measured with small files of one
/// odd thing each.
/// </summary>
sealed partial class OpenableSteps : SmallSteps
{
    public override string Name => "openable";

    static string Long(char c, int count) => new(c, count);

    static string Sum(string cell, int times) => string.Join("+", Enumerable.Repeat(cell, times));

    public override void Run(string folder)
    {
        Names();
        NumberFormats();
        Addresses();
        Cells();
        Formulas();
        Sheets();
        Tables();
        Comments();
        Parts();
        MacroSheets(folder);
        ReadAloud();
        LongLinks();
        OpenDocument();
    }

    /// <summary>The signs a name may hold and begin with.</summary>
    void Names()
    {
        using var book = Workbook.Create("Data");
        foreach (var name in new[] { "x", "_x", "\\xy", "x.y", "x?", "ä", "ß1", "→x", "x→", "x⇄", "x€", "xº", "¡x", "Ω", "名前", "\U0001F600", "x\U0001F600", Long('x', 255) })
        {
            Is("the name " + name[..Math.Min(name.Length, 9)], name, book.Names.Set(name, "=Data!$A$1").Name);
            using var back = Workbook.Open(book.ToArray());
            Is("the name in the file", true, back.Names[name] != null);
        }
        foreach (var name in new[] { "", "1x", "x y", "x«y", "x»", "x£", "€x", "⇄x", "’x", "✅", "x✅", "x\u20B9", "x•", "\\x", "?x", ".x", "x-y", "A1", "R1C1", "_xlnm.x", Long('x', 256) })
            Refused<ArgumentException>("the name '" + name[..Math.Min(name.Length, 9)] + "'", () => book.Names.Set(name, "=Data!$A$1"));
        // Formulas read them, also where one stands behind the blank between two ranges.
        var sheet = book.Sheets[0];
        (sheet["B2"], sheet["B3"]) = (3, 4);
        book.Names.Set("→x", "=Data!$B$1:$B$2");
        book.Names.Set("\U0001F600", "=Data!$B$3");
        sheet.SetFormula("D1", "=SUM(→x)*2");
        sheet.SetFormula("D2", "=SUM(A2:C2 →x)");
        sheet.SetFormula("D3", "=\U0001F600+1");
        sheet.SetFormulaLocal("D4", "=→x \U0001F600");
        book.Calculate();
        Is("formulas with them", "6 3 5 #NULL!", string.Join(" ", Enumerable.Range(0, 4).Select(r => sheet[r, 3].IsText ? sheet[r, 3].Text : sheet[r, 3].Kind == ValueKind.Error ? "#NULL!" : sheet[r, 3].Number.ToString(System.Globalization.CultureInfo.InvariantCulture))));
        // What a file of another program or format names so gets a line for the odd sign.
        Is("odd signs of names", "a_b _x _€a _1 _€ _xlnm.Print_Area", string.Join(" ", new[] { "a«b", "«x", "€a", "1", "€", "_xlnm.Print_Area" }.Select(Openable.Name)));
        Is("the longest formula of a name", 8189, book.Names.Set("most", "=" + Sum("Data!$A$1", 819)).Formula.TrimStart('=').Length);
        Refused<FormatException>("one of 8,199 characters", () => book.Names.Set("more", "=" + Sum("Data!$A$1", 820)));
    }

    /// <summary>Which codes are formats, how a file says them, and how much room it has for one.</summary>
    void NumberFormats()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        foreach (var code in new[] { "[>5]@", "[=1]@", "@;@", "@;0", "0;@;0", "General@", "0;0;0;General General", "0;0;0;0", "\"" + Long('x', 126) + "\"", "\"" + Long('x', 124) + "\"0", string.Concat(Enumerable.Repeat("\\x", 86)) })
            Refused<FormatException>("the format " + code[..Math.Min(code.Length, 20)], () => sheet.SetNumberFormat("A1", code));
        foreach (var (code, filed) in new[]
                 {
                     ("yy%", "yy\\%"), ("d/1", "d/\\1"), ("d.1", "d\\.\\1"), ("yyyy-mm-dd", "yyyy\\-mm\\-dd"), ("0/16", "0/16"), ("# ?/8", "#\\ ?/8"), ("[<5]0;@", "[<5]0;@"),
                     ("\"" + Long('x', 125) + "\"", "\"" + Long('x', 125) + "\""), ("0;0;0;General", "0;0;0;General"), (Long('0', 300), Long('0', 300)),
                 })
        {
            Is("the format " + code[..Math.Min(code.Length, 20)] + " in a file", filed, NumberFormat.Openable(code));
            sheet.SetNumberFormat("A1", code);
        }
        Is("what is no format in a file", "General General", NumberFormat.Openable("@;0") + " " + NumberFormat.Openable("\"" + Long('x', 200) + "\""));
        // General in the fourth section stands for the text.
        book.Culture = Culture.EnUS;
        (sheet["B1"], sheet["B2"], sheet["B3"]) = ("text", true, 5);
        foreach (var cell in new[] { "B1", "B2", "B3" })
            sheet.SetNumberFormat(cell, "0.0;-0;\"zero\";\"<\"General\">\"");
        Is("General for texts", "<text> <TRUE> 5.0", sheet.Text(0, 1) + " " + sheet.Text(1, 1) + " " + sheet.Text(2, 1));
    }

    /// <summary>Addresses whose server's name holds a blank or another sign: the link is refused, and one of another file is written without the sign.</summary>
    void Addresses()
    {
        foreach (var address in new[]
                 {
                     "http://example.com/a b", "http://example.com/%zz", "https://example.com?a b", "http://a b@example.com/", "http://a:8 0/", "http:", "http://", "http:///a", "http:/a/ b",
                     "http://[::1]/", "http://a|b/", "http://a\u00A0b/", "http://a\\ b", "http ://a b", " http://a b", "ftp://a b/", "ftp://a<b/", "file:///C:\\a b.txt", "file://C:/a b", "file:C:\\a b",
                     "file://localhost/a b", @"file:///\\server\a b", "a b", "/a b", @"\a b", "a%zz", "?a b", "#a b", "", "mailto: a", "xyz://a b/", "onenote:http://a b",
                 })
            Is("the address '" + address + "'", (true, address), (Openable.IsAddress(address), Openable.Address(address)));
        foreach (var (address, mended) in new[]
                 {
                     ("http:// example.com", "http://example.com"), ("http://exam ple.com/a b", "http://example.com/a b"), ("http://%20example.com/", "http://example.com/"), ("http:/ /a", "http://a"), ("http:a b", "http:ab"),
                     ("HTTPS://a%zz/", "HTTPS://azz/"), ("http://a<b>\"{}`^/", "http://ab/"), ("http://me@a b:80/c d", "http://me@ab:80/c d"), ("http://a?b@c d/", "http://a?b@cd/"), ("http://[::1 ]/", "http://[::1]/"),
                     ("ftp://a%20b/", "ftp://ab/"), ("file:// a", "file://a"), ("file:///a b", "file:///ab"), ("file:a b", "file:ab"), (@"\\a b\c d", @"\\ab\c d"), ("//a b/c", "//ab/c"),
                 })
            Is("the address '" + address + "'", (false, mended), (Openable.IsAddress(address), Openable.Address(address)));
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        Refused<ArgumentException>("a server with a blank", () => sheet.SetHyperlink("A1", "http:// example.com"));
        Is("nothing done for it", (true, 0), (sheet["A1"].IsEmpty, sheet.Hyperlinks.Count));
        Refused<ArgumentException>("a tip of 256 characters", () => sheet.SetHyperlink("A1", "https://example.com", tip: Long('x', 256)));
        Refused<ArgumentException>("a place of 2,085 characters", () => sheet.SetHyperlinkToPlace("A1", Long('x', 2085)));
        Refused<ArgumentException>("a text of 2,085 characters", () => sheet.SetHyperlink("A1", "https://example.com", Long('x', 2085)));
        sheet.SetHyperlink("A1", "https://example.com/" + Long('x', 3000), tip: Long('x', 255));
        sheet.SetHyperlink("A2:B2", "https://example.com/" + Long('x', 3000));
        Refused<ArgumentException>("another address with a blank", () => sheet.ChangeHyperlink(sheet.Hyperlinks[0], "http://a b/", null, null));
        Is("a long address and what is written for it", "2084", string.Join(" ", Display().Matches(Text(book.ToArray(), "/xl/worksheets/sheet1.xml")).Select(m => m.Groups[1].Length)));
    }

    /// <summary>Texts and numbers no cell holds.</summary>
    void Cells()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        (sheet["A1"], sheet["A2"]) = (Long('x', 32767), Long('x', 40000));
        (sheet["A3"], sheet["A4"], sheet["A5"]) = (double.NaN, double.PositiveInfinity, double.MaxValue);
        sheet["A6"] = string.Concat(Enumerable.Repeat("x\r\n", 11000));
        Is("the longest text", "32767 32767 32767", sheet["A1"].Text.Length + " " + sheet["A2"].Text.Length + " " + sheet["A6"].Text.Length);
        Is("numbers that are none", (CellError.Number, CellError.Number, ValueKind.Number), (sheet["A3"].Error, sheet["A4"].Error, sheet["A5"].Kind));
        Refused<ArgumentException>("a font whose name holds nothing", () => sheet.Format("A1", new FormatChange { FontName = "a\0b" }));
    }

    /// <summary>Formulas as long as a file holds them, and one that grows beyond.</summary>
    void Formulas()
    {
        // The names of sheets take no room in the binary formats, whose formulas say a number for each.
        const string Named = "A sheet of a name as long as can";
        using var book = Workbook.Create("Data", Named[..31]);
        book.Culture = Culture.EnUS;
        var sheet = book.Sheets[0];
        book.Sheets[1]["B2"] = 1;
        sheet.SetFormula("D1", Sum($"'{Named[..31]}'!$B$2", 210));
        Refused<FormatException>("a formula of 8,194 characters", () => sheet.SetFormula("D2", Sum("$B$2", 1638) + "+100"));
        Refused<FormatException>("one typed", () => sheet.SetFormulaLocal("D2", "=" + Sum("$B$2", 1700)));
        Is("nothing done for it", true, sheet["D2"].IsEmpty && !sheet.HasFormula(1, 3));
        book.Calculate();
        book.Sheets[1].InsertRows(1, 9);
        sheet.SetFormula("E1", "D1+1");
        book.Calculate();
        Is("a formula that has grown", (8400, "210", "211"), (sheet.Formula(0, 3)!.Length, sheet.Text(0, 3), sheet.Text(0, 4)));
        using (var back = Workbook.Open(book.ToArray()))
            Is("in an .xlsx its value alone", (null, "210", "=D1+1"), (back.Sheets[0].Formula(0, 3), back.Sheets[0].Text(0, 3), back.Sheets[0].Formula(0, 4)));
        foreach (var kind in new[] { WorkbookFormat.Binary, WorkbookFormat.Excel97 })
        {
            using var back = Workbook.Open(book.ToArray(kind));
            Is(kind + " holds it", 8400, back.Sheets[0].Formula(0, 3)?.Length);
            using var again = Workbook.Open(back.ToArray());
            Is(kind + " saved as .xlsx", (null, "210", "=D1+1"), (again.Sheets[0].Formula(0, 3), again.Sheets[0].Text(0, 3), again.Sheets[0].Formula(0, 4)));
        }
    }

    /// <summary>Page breaks, margins and messages.</summary>
    void Sheets()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        for (var i = 1; i <= 1023; i++)
        {
            sheet.AddRowBreak(i);
            sheet.AddColumnBreak(i);
        }
        sheet.AddRowBreak(5);
        Refused<InvalidOperationException>("the 1,024th break of rows", () => sheet.AddRowBreak(1024));
        Refused<InvalidOperationException>("the 1,024th break of columns", () => sheet.AddColumnBreak(1024));
        Refused<ArgumentOutOfRangeException>("a margin without end", () => sheet.PageSetup = sheet.PageSetup with { Margins = new PageMargins(double.PositiveInfinity, 0, 0, 0, 0, 0) });
        Refused<ArgumentException>("a message of 256 characters", () => sheet.SetValidation("A2", DataValidation.Message(Long('x', 256))));
        Refused<ArgumentException>("a title of 33 characters", () => sheet.SetValidation("A2", DataValidation.Message("x", Long('x', 33))));
        sheet.SetValidation("A2", DataValidation.Message(Long('x', 255), Long('x', 32)));
    }

    /// <summary>The names of a table's columns: cut at 255 characters, at 252 where they get a number, and one that is cut leaves its name to one that has it whole.</summary>
    void Tables()
    {
        string Heads(params string[] heads)
        {
            using var book = Workbook.Create("Data");
            var sheet = book.Sheets[0];
            for (var i = 0; i < heads.Length; i++)
                sheet[0, i] = heads[i];
            sheet["A2"] = 1;
            var table = sheet.AddTable(new RangeRef(0, 0, 2, heads.Length - 1), "Goods");
            Is("the cells say it too", true, table.Columns.Select((c, i) => sheet[0, i].Text == c.Name).All(same => same));
            return string.Join(" ", table.Columns.Select(c => c.Name.Length + c.Name[^3..]));
        }
        Is("one of 300", "255xxx 3bbb", Heads(Long('x', 300), "bbb"));
        Is("two of 300", "255xxx 253xx2 3bbb", Heads(Long('x', 300), Long('x', 300), "bbb"));
        Is("two of 253", "253xxx 253xx2 3bbb", Heads(Long('x', 253), Long('x', 253), "bbb"));
        Is("300 before 255", "253xx2 255xxx 3bbb", Heads(Long('x', 300), Long('x', 255), "bbb"));
        Is("255 before 300", "255xxx 253xx2 3bbb", Heads(Long('x', 255), Long('x', 300), "bbb"));
        Is("eleven of 300", "255xxx 253xx2 253xx3 253xx4 253xx5 253xx6 253xx7 253xx8 253xx9 254x10 254x11", Heads([.. Enumerable.Repeat(Long('x', 300), 11)]));
        using var renamed = Workbook.Create("Data");
        var data = renamed.Sheets[0];
        (data["A1"], data["B1"], data["A2"]) = ("a", "b", 1);
        var goods = data.AddTable("A1:B3", "Goods");
        Refused<ArgumentException>("a name of 256 characters", () => goods.Columns[1].Name = Long('q', 256));
        data["B1"] = Long('q', 300);
        Is("a head typed anew", (255, 255), (renamed.Tables["Goods"]!.Columns[1].Name.Length, data["B1"].Text.Length));
    }

    /// <summary>Notes and threads of comments, their length and the signs XML has no room for.</summary>
    void Comments()
    {
        const string Odd = "a\u0001b _x0041_ c";
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet.SetNote("A1", Long('x', 40000));
        sheet.SetNote("A2", Odd);
        var thread = sheet.AddComment("A3", Odd, "Ann");
        thread.Reply(Long('x', 40000), "Bob");
        sheet.AddComment("A4", Long('x', 40000), "Ann");
        Is("the length of notes and comments", "32767 32767 32767", $"{sheet.Note(0, 0)!.Text.Length} {thread.Comments[1].Text.Length} {sheet.Comment("A4")!.Comments[0].Text.Length}");
        using var back = Workbook.Open(book.ToArray());
        Is("odd signs in a note and a comment", Odd + "|" + Odd, back.Sheets[0].Note(1, 0)!.Text + "|" + back.Sheets[0].Comment("A3")!.Comments[0].Text);
        Is("as the file says them", true, Text(book.ToArray(), "/xl/threadedComments/threadedComment1.xml").Contains(">a_x0001_b _x005F_x0041_ c<", StringComparison.Ordinal));
    }

    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        Relating = "http://schemas.openxmlformats.org/package/2006/relationships", Sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>A part of a small workbook as it is put right for a file, from the markup it had; the root's namespaces stay out.</summary>
    static string Mended(string part, string markup, params (string Part, string Markup)[] others)
    {
        const string Space = $" xmlns=\"{Main}\" xmlns:r=\"{Office}\"";
        var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            [OpcPackage.ContentTypesPart] = $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"{Sheet}sheet.main+xml\"/></Types>",
            ["/_rels/.rels"] = $"<Relationships xmlns=\"{Relating}\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>",
            ["/xl/_rels/workbook.xml.rels"] = $"<Relationships xmlns=\"{Relating}\"><Relationship Id=\"rId1\" Type=\"{Office}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{Office}/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId3\" Type=\"{Office}/sharedStrings\" Target=\"sharedStrings.xml\"/><Relationship Id=\"rId4\" Type=\"{Office}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/></Relationships>",
            ["/xl/workbook.xml"] = "<workbook><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
            ["/xl/worksheets/sheet1.xml"] = "<worksheet><sheetData/></worksheet>",
            ["/xl/styles.xml"] = "<styleSheet/>",
            ["/xl/sharedStrings.xml"] = "<sst/>",
            ["/xl/externalLinks/externalLink1.xml"] = "<externalLink/>",
            [part] = markup,
        };
        foreach (var (name, other) in others)
            parts[name] = other;
        using var package = OpcPackage.Open(SigningKit.Pack(parts.ToDictionary(p => p.Key, p => Encoding.UTF8.GetBytes(First().Replace(p.Value, p.Key.EndsWith(".rels", StringComparison.Ordinal) || p.Key == OpcPackage.ContentTypesPart ? "$0" : "$0" + Space, 1)))));
        var saved = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        Openable.Settle(package, "/xl/workbook.xml", saved);
        var text = Encoding.UTF8.GetString(saved.TryGetValue(part, out var bytes) ? bytes ?? [] : package.ReadBytes(part));
        return Declaration().Replace(text, "").Replace(Space, "", StringComparison.Ordinal).Replace(" />", "/>", StringComparison.Ordinal);
    }

    /// <summary>The parts of files of other formats as they are put right.</summary>
    void Parts()
    {
        void Mend(string what, string part, string markup, string wanted) => Is(what, wanted, Mended(part, markup));
        const string Styles = "/xl/styles.xml", Book = "/xl/workbook.xml", Link = "/xl/externalLinks/externalLink1.xml", Ways = "/xl/externalLinks/_rels/externalLink1.xml.rels";
        Mend("fonts", Styles, $"<styleSheet><fonts><font><sz val=\"0\"/><name val=\"\"/></font><font><sz val=\"500\"/><name val=\"{Long('x', 40)}\"/></font><font><sz val=\"8\"/><name val=\"Arial\"/></font></fonts></styleSheet>",
            $"<styleSheet><fonts><font><sz val=\"1\"/></font><font><sz val=\"409\"/><name val=\"{Long('x', 31)}\"/></font><font><sz val=\"8\"/><name val=\"Arial\"/></font></fonts></styleSheet>");
        Mend("colors, stops and codes", Styles, "<styleSheet><numFmts><numFmt numFmtId=\"164\" formatCode=\"yy%\"/><numFmt numFmtId=\"165\" formatCode=\"@;0\"/></numFmts><fonts><font><color theme=\"12\"/></font><font><color indexed=\"250\"/></font><font><color indexed=\"240\"/></font></fonts><fills><fill><gradientFill><stop position=\"1.5\"><color theme=\"4\"/></stop></gradientFill></fill></fills></styleSheet>",
            "<styleSheet><numFmts><numFmt numFmtId=\"164\" formatCode=\"yy\\%\"/><numFmt numFmtId=\"165\" formatCode=\"General\"/></numFmts><fonts><font><color auto=\"1\"/></font><font><color auto=\"1\"/></font><font><color indexed=\"240\"/></font></fonts><fills><fill><gradientFill><stop position=\"1\"><color theme=\"4\"/></stop></gradientFill></fill></fills></styleSheet>");
        Mend("numbers of nothing", Styles, "<styleSheet><fonts><font/></fonts><fills><fill/><fill/></fills><cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf fontId=\"1\" fillId=\"1\" borderId=\"7\"/></cellXfs><cellStyles><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/><cellStyle name=\"Gone\" xfId=\"1\"/><cellStyle name=\"New\" xfId=\"0\" builtinId=\"60\" customBuiltin=\"1\"/></cellStyles></styleSheet>",
            "<styleSheet><fonts><font/></fonts><fills><fill/><fill/></fills><cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf fontId=\"0\" fillId=\"1\" borderId=\"7\"/></cellXfs><cellStyles><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/><cellStyle name=\"New\" xfId=\"0\"/></cellStyles></styleSheet>");
        Mend("sheets", Book, "<workbook><bookViews><workbookView tabRatio=\"5000\"/></bookViews><sheets><sheet name=\"A\" sheetId=\"1\" state=\"hidden\" r:id=\"rId1\"/><sheet name=\"B\" sheetId=\"1\" state=\"veryHidden\" r:id=\"rId1\"/><sheet name=\"C\" sheetId=\"70000\" state=\"hidden\" r:id=\"rId1\"/></sheets></workbook>",
            "<workbook><bookViews><workbookView tabRatio=\"1000\"/></bookViews><sheets><sheet name=\"A\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"B\" sheetId=\"2\" state=\"veryHidden\" r:id=\"rId1\"/><sheet name=\"C\" sheetId=\"3\" state=\"hidden\" r:id=\"rId1\"/></sheets></workbook>");
        Mend("names", Book, $"<workbook><definedNames><definedName name=\"a\" comment=\"{Long('x', 300)}\">1</definedName><definedName name=\"b\">{Sum("$A$1", 2000)}</definedName></definedNames></workbook>",
            $"<workbook><definedNames><definedName name=\"a\" comment=\"{Long('x', 255)}\">1</definedName><definedName name=\"b\">#REF!</definedName></definedNames></workbook>");
        Mend("texts", "/xl/sharedStrings.xml", $"<sst><si><t>{Long('x', 32768)}</t></si><si><r><t>{Long('y', 32000)}</t></r><r><t>{Long('z', 1000)}</t></r></si><si><t>short</t></si></sst>",
            $"<sst><si><t>{Long('x', 32767)}</t></si><si><r><t>{Long('y', 32000)}</t></r><r><t>{Long('z', 767)}</t></r></si><si><t>short</t></si></sst>");
        Mend("what another program gives", Link, "<externalLink><ddeLink><ddeItems><ddeItem name=\"a\"/><ddeItem name=\"A\"/><ddeItem name=\"\"/><ddeItem name=\"b\"/></ddeItems></ddeLink></externalLink>",
            "<externalLink><ddeLink><ddeItems><ddeItem name=\"a\"/><ddeItem name=\"b\"/></ddeItems></ddeLink></externalLink>");
        foreach (var (address, wanted) in new[]
                 {
                     ("file:///C:\\Downloads[2]\\Book[1].xls", "file:///C:\\Downloads[2]\\Book(1).xls"), ("other%5b1%5D.xls", "other(1).xls"), ("http:// example.com/a.xls", "http://example.com/a.xls"), ("plain.xls", "plain.xls"),
                 })
            Mend("the file " + address, Ways, $"<Relationships xmlns=\"{Relating}\"><Relationship Id=\"rId1\" Type=\"{Office}/externalLinkPath\" Target=\"{address}\" TargetMode=\"External\"/></Relationships>",
                $"<Relationships xmlns=\"{Relating}\"><Relationship Id=\"rId1\" Type=\"{Office}/externalLinkPath\" Target=\"{wanted}\" TargetMode=\"External\"/></Relationships>");
        var many = Sum("A1", 3000);
        Mend("formulas", "/xl/worksheets/sheet1.xml", $"<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><f>{many}</f><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:C1\" si=\"0\">{many}</f><v>2</v></c><c r=\"C1\"><f t=\"shared\" si=\"0\"/><v>3</v></c><c r=\"D1\" cm=\"1\"><f t=\"array\" ref=\"D1\">{many}</f><v>4</v></c><c r=\"E1\"><f>A1</f><v>5</v></c></row></sheetData></worksheet>",
            "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c><c r=\"C1\"><v>3</v></c><c r=\"D1\"><v>4</v></c><c r=\"E1\"><f>A1</f><v>5</v></c></row></sheetData></worksheet>");

        Mend("what stands behind the cells", "/xl/worksheets/sheet1.xml", $"<worksheet><sheetData/><dataValidations count=\"1\"><dataValidation type=\"list\" prompt=\"{Long('x', 300)}\" error=\"{Long('y', 255)}\" sqref=\"A1\"><formula1>A2:A5</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref=\"A1\" location=\"{Long('p', 3000)}\" tooltip=\"{Long('t', 256)}\" display=\"{Long('d', 2085)}\"/></hyperlinks><headerFooter><oddHeader>&amp;L{Long('h', 300)}</oddHeader></headerFooter></worksheet>",
            $"<worksheet><sheetData/><dataValidations count=\"1\"><dataValidation type=\"list\" prompt=\"{Long('x', 255)}\" error=\"{Long('y', 255)}\" sqref=\"A1\"><formula1>A2:A5</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref=\"A1\" location=\"{Long('p', 2084)}\" tooltip=\"{Long('t', 255)}\" display=\"{Long('d', 2084)}\"/></hyperlinks><headerFooter><oddHeader>&amp;L{Long('h', 253)}</oddHeader></headerFooter></worksheet>");
        string Breaks(int count) => $"<worksheet><sheetData/><rowBreaks count=\"{count}\" manualBreakCount=\"{count}\">{string.Concat(Enumerable.Range(1, count).Select(i => $"<brk id=\"{i}\" man=\"1\"/>"))}</rowBreaks></worksheet>";
        Mend("page breaks", "/xl/worksheets/sheet1.xml", Breaks(1500), Breaks(1023));

        // The way through a binary workbook: a font without a name is the first one's, in the file and on the sheet.
        using var book = Workbook.Create("Data");
        book.Sheets[0].Format("A1", new FormatChange { FontName = "Arial", FontSize = 20 });
        var odd = SigningKit.Change(book.ToArray(), (Styles, bytes => Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(bytes!).Replace("\"Arial\"", "\"\"", StringComparison.Ordinal))));
        using var opened = Workbook.Open(odd);
        using var binary = Workbook.Open(opened.ToArray(WorkbookFormat.Binary));
        using var old = Workbook.Open(opened.ToArray(WorkbookFormat.Excel97));
        Is("a font without a name", "Calibri 20, Calibri 20, Calibri 20", string.Join(", ", new[] { opened, binary, old }.Select(b => b.Sheets[0].Style(0, 0).Font).Select(f => f.Name + " " + f.Size)));
        // A sheet the workbook names by nothing is an empty one.
        var lost = SigningKit.Change(binary.ToArray(WorkbookFormat.Binary), ("/xl/_rels/workbook.bin.rels", bytes => Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(bytes!).Replace("Id=\"rId1\"", "Id=\"rId77\"", StringComparison.Ordinal))));
        using var mended = Workbook.Open(lost);
        mended.Sheets[0]["B2"] = "here";
        foreach (var kind in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97 })
        {
            using var back = Workbook.Open(mended.ToArray(kind));
            Is("a sheet without a part, " + kind, ("Data", "here"), (back.Sheets[0].Name, back.Sheets[0].Text(1, 1)));
        }
    }

    /// <summary>A workbook with a sheet of macros saved as one that holds none: a plain sheet, without its formulas.</summary>
    void MacroSheets(string folder)
    {
        using var book = Workbook.Create("Data");
        var macros = book.AddMacroSheet();
        (macros["A1"], macros["A5"]) = ("run", 7);
        macros.SetFormula("A2", "=RETURN(5)");
        book.Sheets[0].SetFormula("A1", $"={macros.Name}!A5+1");
        book.Calculate();
        var path = Path.Combine(folder, "plain.xlsx");
        book.Save(path);
        using var plain = Workbook.Open(path);
        var sheet = plain.Sheets[1];
        Is("the sheet", (SheetKind.Worksheet, macros.Name, "run", "", null, "7"), (sheet.Kind, sheet.Name, sheet.Text(0, 0), sheet.Text(1, 0), sheet.Formula(1, 0), sheet.Text(4, 0)));
        Is("what names its cells", ($"={macros.Name}!A5+1", "8"), (plain.Sheets[0].Formula(0, 0), plain.Sheets[0].Text(0, 0)));
        using var package = OpcPackage.Open(File.ReadAllBytes(path));
        Is("its part", (0, true), (package.PartNames.Count(p => package.ContentType(p).Contains("macrosheet", StringComparison.OrdinalIgnoreCase)), package.Relationships("/xl/workbook.xml").Count(r => r.Is("worksheet")) == 2));
        using var binary = Workbook.Open(book.ToArray(WorkbookFormat.Binary));
        Is("in a binary workbook it stays one", (SheetKind.Macro, "=RETURN(5)"), (binary.Sheets[1].Kind, binary.Sheets[1].Formula(1, 0)));
    }

    /// <summary>
    /// How a text is read aloud, in an .xls: it begins a record of its own where the one before has no room for all of it. Excel opens no file in which its first bytes
    /// are parted (measured with a record's end at each place of three texts).
    /// </summary>
    void ReadAloud()
    {
        const int Record = 8224;
        var parted = new List<int>();
        for (var gap = 0; gap <= 40; gap++)
        {
            using var made = Workbook.Create("Data");
            (made.Sheets[0]["A1"], made.Sheets[0]["A2"]) = (Long('x', Record - 8 - 3 - gap), "abc");
            var file = SigningKit.Change(made.ToArray(), ("/xl/sharedStrings.xml", bytes => Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(bytes!).Replace("<t>abc</t>", "<t>abc</t><phoneticPr fontId=\"0\" type=\"noConversion\"/>", StringComparison.Ordinal))));
            using var book = Workbook.Open(file);
            var old = book.ToArray(WorkbookFormat.Excel97);
            // The data of ExtRst: 1, its length, the font, the look, no runs.
            if (old.AsSpan().IndexOf((ReadOnlySpan<byte>)[1, 0, 12, 0, 0, 0, 0x37, 0, 0, 0, 0, 0, 0, 0, 0, 0]) < 0)
                parted.Add(gap);
            using var back = Workbook.Open(old);
            if (back.Sheets[0].Text(1, 0) != "abc")
                parted.Add(gap);
        }
        Is("places where it is parted", "", string.Join(" ", parted));
    }

    /// <summary>
    /// Links in an .xls: a file's path of more than 260 characters stands there in Unicode as well, and the text shown gives way where one record has no room for all
    /// (measured: Excel opens no file without the one, nor one in which an address is parted).
    /// </summary>
    void LongLinks()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet.SetHyperlink("A1", "https://example.com/" + Long('x', 2000), Long('t', 2084));
        sheet.SetHyperlink("A2", "file:///C:/" + Long('x', 257), "short");
        sheet.SetHyperlink("A3", "file:///C:/" + Long('y', 258), "short");
        sheet.SetHyperlink("A4", "https://example.com/", Long('t', 2084));
        var old = book.ToArray(WorkbookFormat.Excel97);
        Is("paths in Unicode", (false, true), (Holds('x'), Holds('y')));
        using var back = Workbook.Open(old);
        Is("the addresses read back", "2020 260 261 20", string.Join(" ", back.Sheets[0].Hyperlinks.Select(l => l.Address!.Replace("file:///", "", StringComparison.Ordinal).Length)));
        Is("the text of the first", 2050, Display().Match(Text(back.ToArray(), "/xl/worksheets/sheet1.xml")).Groups[1].Length);

        bool Holds(char c) => old.AsSpan().IndexOf(Encoding.Unicode.GetBytes(@"C:\" + Long(c, 200))) >= 0;
    }

    /// <summary>What an OpenDocument file names with signs Excel takes in no name, and a place of 3,000 characters.</summary>
    void OpenDocument()
    {
        const string Names = "urn:oasis:names:tc:opendocument:xmlns:";
        string Formula(string formula) => $"<table:table-cell table:formula=\"of:={formula}\" office:value-type=\"float\" office:value=\"0\"/>";
        string Name(string name) => $"<table:named-range table:name=\"{name}\" table:base-cell-address=\"$Data.$A$1\" table:cell-range-address=\"$Data.$A$1\"/>";
        var file = $"<office:document xmlns:office=\"{Names}office:1.0\" xmlns:table=\"{Names}table:1.0\" xmlns:text=\"{Names}text:1.0\" xmlns:of=\"{Names}of:1.2\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.spreadsheet\"><office:body><office:spreadsheet><table:table table:name=\"Data\"><table:table-column table:number-columns-repeated=\"5\"/><table:table-row>"
            + $"<table:table-cell office:value-type=\"float\" office:value=\"4\"><text:p>4</text:p></table:table-cell>{Formula("[.A1]+a«b»")}{Formula("€x*2")}{Formula("SUM(→x;1)")}"
            + $"<table:table-cell office:value-type=\"string\"><text:p><text:a xlink:type=\"simple\" xlink:href=\"#{Long('p', 3000)}\">x</text:a></text:p></table:table-cell>"
            + $"</table:table-row></table:table><table:named-expressions>{Name("a«b»")}{Name("€x")}{Name("→x")}{Name(Long('n', 300))}</table:named-expressions></office:spreadsheet></office:body></office:document>";
        using var book = Workbook.Open(Encoding.UTF8.GetBytes(file));
        var sheet = book.Sheets[0];
        book.Calculate();
        Is("names of an OpenDocument file", "=A1+a_b_ 8 =_€x*2 8 =SUM(→x,1) 5", string.Join(" ", Enumerable.Range(1, 3).Select(c => sheet.Formula(0, c) + " " + sheet[0, c].Number)));
        Is("a long name", true, book.Names[Long('n', 255)] != null);
        Is("a long place", 2084, sheet.Hyperlinks[0].Location!.Length);
    }

    static string Text(byte[] file, string part)
    {
        using var package = OpcPackage.Open(file);
        return Encoding.UTF8.GetString(package.ReadBytes(part));
    }

    [GeneratedRegex("<hyperlink [^>]*display=\"([^\"]*)\"")]
    private static partial Regex Display();

    [GeneratedRegex(@"^<\w+")]
    private static partial Regex First();

    [GeneratedRegex(@"^\uFEFF?<\?xml[^>]*\?>\s*")]
    private static partial Regex Declaration();
}
