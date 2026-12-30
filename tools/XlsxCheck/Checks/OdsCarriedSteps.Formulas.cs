using System.Net;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

public sealed partial class OdsCarriedSteps
{
    /// <summary>A cell with a formula in the file's own words, and the value the file gives.</summary>
    static string Formula(string formula, double value = 7) => $"<table:table-cell table:formula=\"{WebUtility.HtmlEncode(formula)}\" office:value-type=\"float\" office:value=\"{value.ToString("R", System.Globalization.CultureInfo.InvariantCulture)}\"/>";

    static string Named(string name, string formula, string from = "$S.$A$1") =>
        $"<table:named-expression table:name=\"{name}\" table:base-cell-address=\"{from}\" table:expression=\"{WebUtility.HtmlEncode(formula)}\"/>";

    static string Told(Workbook book) => string.Join("; ", book.Names.OrderBy(n => n.Name, StringComparer.Ordinal).Select(n => $"{n.Name} {n.Formula}"));

    /// <summary>Formulas that say less than Excel needs, or what it has no words for.</summary>
    void Fewer()
    {
        // What the file says, and the formula it is in Excel's words; null where Excel would open no workbook that holds it: its value stays.
        var formulas = new (string Said, string? Formula)[]
        {
            ("of:=[#REF!]", "=#REF!"), ("of:=SUM([#REF!];1)", "=SUM(#REF!,1)"), ("of:=SUM([.#REF!1:.B2])", "=SUM(#REF!)"), ("of:=[$Gone.A1]+1", "=Gone!A1+1"), ("of:=[$#REF!.A1]+1", "=#REF!+1"), ("of:=SUM([$#REF!.$A$1:.$B$2])", "=SUM(#REF!)"),
            ("of:=IF([.B1]>1)", "=IF(B1>1,TRUE)"), ("of:=ROUND([.B1])", "=ROUND(B1,0)"), ("of:=ROUNDUP([.B1])+ROUNDDOWN([.B1])", "=ROUNDUP(B1,0)+ROUNDDOWN(B1,0)"),
            ("of:=CHISQDIST(1;2)", "=_xlfn.CHISQ.DIST(1,2,TRUE)"), ("of:=FDIST(1;2;3)", "=_xlfn.F.DIST(1,2,3,TRUE)"), ("of:=GAMMADIST(1;2;3)", "=_xlfn.GAMMA.DIST(1,2,3,TRUE)"), ("of:=HYPGEOMDIST(1;2;3;9)", "=_xlfn.HYPGEOM.DIST(1,2,3,9,FALSE)"),
            ("of:=LOGINV(0.5)", "=_xlfn.LOGNORM.INV(0.5,0,1)"), ("of:=LOGNORMDIST(2;1)", "=_xlfn.LOGNORM.DIST(2,1,1,TRUE)"), ("of:=NORMDIST(1;0;2)", "=_xlfn.NORM.DIST(1,0,2,TRUE)"), ("of:=POISSON(1;2)", "=_xlfn.POISSON.DIST(1,2,TRUE)"),
            ("of:=([.B1]>1)AND([.C1]>1)", "=AND((B1>1),(C1>1))"), ("of:=([.B1]>1)OR([.C1]>1)AND([.C1]>9)", "=AND(OR((B1>1),(C1>1)),(C1>9))"), ("of:=COM.MICROSOFT.LAMBDA(_xlpm.x;_xlpm.y;_xlpm.x+_xlpm.y)(3;4)", "=_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y)(3,4)"), ("of:=LAMBDA(x;y;x+y)(3;4)", null),
            ("of:=ROW({1;2;3})", null), ("of:=SUMIF({1;2};1)", null), ("of:=LAMBDA(1;2)", null), ("of:=NOWHERE.OF.ALL([.B1]", null), ("of:=[#REF!]&\"a\"", "=#REF!&\"a\""),
        };
        using var book = Workbook.Open(Book(string.Concat(formulas.Select(f => Row(Formula(f.Said), Number(5), Number(2))))));
        var sheet = book.Sheets[0];
        for (var r = 0; r < formulas.Length; r++)
            Is("formula " + formulas[r].Said, $"{formulas[r].Formula ?? "-"} 7", $"{sheet.Formula(r, 0) ?? "-"} {sheet[r, 0].Number}");
        // Its own words again, and Excel's.
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
        Is("formulas kept in Excel's file", string.Join(" | ", formulas.Select(f => f.Formula ?? "-")), string.Join(" | ", formulas.Select((_, r) => again.Sheets[0].Formula(r, 0) ?? "-")));
    }

    /// <summary>Names whose formula is told from a cell, and that say no sheet.</summary>
    void Based()
    {
        var names = Named("up", "of:=[.B1]", "$S.$B$2") + Named("left", "of:=[.A2]*10", "$S.$B$2") + Named("fixed", "of:=[.$B$2]") + Named("sheet", "of:=[$S.$A$1]+[.B1]") + Named("block", "of:=SUM([.A1:.B2])", "$S.$C$3") + Named("other", "of:=[$Two.A1]", "$S.$B$2");
        var rows = string.Concat(Enumerable.Range(0, 5).Select(r => Row([.. Enumerable.Range(0, 5).Select(c => Number(r * 10 + c))])));
        var file = Book(rows, after: "<table:table table:name=\"Two\"><table:table-column/>" + rows.Replace("office:value=\"", "office:value=\"9", StringComparison.Ordinal) + "</table:table><table:named-expressions>" + names + "</table:named-expressions>");
        const string wanted = "block =SUM(!XFC1048575:XFD1048576); fixed =!$B$2; left =!XFD1*10; other =Two!XFD1048576; sheet =S!$A$1+!B1; up =!A1048576";
        using var book = Workbook.Open(file);
        Is("names told from a cell", wanted, Told(book));
        // Every name in the cell D4 of either sheet, whose neighbours hold numbers that tell which it stands for.
        static string Values(Workbook book) => string.Join(" | ", book.Sheets.Take(2).Select(sheet => string.Join(' ', new[] { "up", "left", "fixed", "sheet", "block", "other" }.Select(name =>
        {
            sheet.SetFormula("D4", "=" + name);
            book.Calculate();
            return sheet["D4"].ToString();
        }))));
        var values = Values(book);
        Is("names moving with the cell", "23 320 11 34 66 922 | 923 9320 911 934 3666 922", values);
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97, WorkbookFormat.OpenDocument })
        {
            using var again = Workbook.Open(book.ToArray(format));
            again.Calculate();
            Is($"names moving with the cell in {format}", values, Values(again));
        }
        // A name the program is given without a sheet is one of the sheet it is used on.
        using var made = Workbook.Create("One", "Two");
        made.Names.Set("x", "!$B$2");
        made.Names.Set("y", "SUM(!$B$2:$B$3)");
        made.Names.Set("w", "$B$2");
        made.Names.Set("z", "B2", made.Sheets[0]);
        Is("names given without a sheet", "w =One!$B$2; x =!$B$2; y =SUM(!$B$2:$B$3); z =One!B2", Told(made));
        (made.Sheets[0]["B2"], made.Sheets[1]["B2"], made.Sheets[1]["B3"]) = (4, 5, 6);
        made.Sheets[1].SetFormula("A1", "=x+y");
        using var kept = Workbook.Open(Saved(made));
        kept.Calculate();
        Is("and from OpenDocument again", "16", kept.Sheets[1]["A1"].ToString());
    }

    /// <summary>Names that read as cells, as cells by numbers or as a logical value, which other programs give.</summary>
    void Taken()
    {
        foreach (var name in new[] { "c", "R1C1", "day1", "a1.b2", "Z1S1", "TRUE1", "abc" })
        {
            using var book = Workbook.Open(Book(Row(Formula($"of:={name}+1"), Number(5)), after: "<table:named-expressions>" + Named(name, "of:=[$S.$B$1]") + "</table:named-expressions>"));
            book.Calculate();
            Is($"name {name}", $"{name} =S!$B$1 | 6", $"{Told(book)} | {book.Sheets[0]["A1"]}");
            foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97, WorkbookFormat.OpenDocument })
            {
                using var again = Workbook.Open(book.ToArray(format));
                again.Sheets[0]["B1"] = 8;
                again.Calculate();
                // A cell the older format has no room for: Excel gives such a name another one when it opens the file.
                var kept = name == "day1" && format == WorkbookFormat.Excel97 ? "_day1" : name;
                Is($"name {name} in {format}", $"{kept} =S!$B$1 | 9", $"{Told(again)} | {again.Sheets[0]["A1"]}");
            }
        }
    }

    /// <summary>What a rule of Excel's has no room for: references joined to one, constants of several values, cells that are gone.</summary>
    void Ruled()
    {
        using (var book = Workbook.Create("S", "Gone"))
        {
            var sheet = book.Sheets[0];
            foreach (var formula in new[] { "SUM({1,2})=3", "SUM((A1,B1))=3", "SUM(A1:B2 B1:C2)=3", "SUM(A1:A2:A3)=3" })
            {
                Refused<InvalidOperationException>($"a validation by {formula}", () => sheet.SetValidation("A1", DataValidation.Custom(formula)));
                Refused<InvalidOperationException>($"a format by {formula}", () => sheet.AddConditionalFormat("A1", ConditionalRule.Formula(formula)));
            }
            Refused<FormatException>("two languages in one section of a format", () => sheet.SetNumberFormat(0, 0, "[$-409]#,##0.00 [$USD-409]"));
            sheet.SetNumberFormat(0, 0, "[$-409]#,##0.00;[$USD-409]0");
            Is("one in each of two sections", "[$-409]#,##0.00;[$USD-409]0", sheet.Style(0, 0).NumberFormatCode);
            sheet.SetValidation("B1", DataValidation.Custom("=Gone!A1=1"));
            sheet.AddConditionalFormat("B2", ConditionalRule.Formula("=Gone!A1=1"));
            book.DeleteSheet(book.Sheets[1]);
            var content = Part(Saved(book), "content.xml");
            Is("a rule by a sheet that is gone", "of:is-true-formula([.#REF!]=1)", string.Join(' ', content.Descendants().Where(e => e.Name.LocalName == "content-validation").Select(e => Of(e, "condition"))));
        }
        // Lists longer than Excel takes in any way: its files hold them taken apart at their commas, and as they are for this engine.
        var entries = Enumerable.Range(10, 90).Select(i => $"{i / 10},{i % 10}").ToArray();
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            sheet.SetValidation("A1", DataValidation.List(entries));
            foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.OpenDocument })
            {
                using var again = Workbook.Open(book.ToArray(format));
                Is($"a long list with commas in {format}", string.Join('|', entries), string.Join('|', again.Sheets[0].Validation(0, 0)?.Entries ?? []));
            }
        }
    }

    /// <summary>Formulas into another workbook, with the values kept of it: this engine's in both formats, and as LibreOffice writes them.</summary>
    void Afar()
    {
        static string Shown(Workbook book, int count) => string.Join(" | ", Enumerable.Range(0, count).Select(r => $"{book.Sheets[0].Formula(r, 0)} {book.Sheets[0][r, 0]}"));
        static string Sources(Workbook book) => string.Join("; ", book.LinkSources.Select(l => $"{l.Path} {string.Join(',', l.Sheets)}"));
        using var other = Workbook.Create("One", "My Sheet");
        (other.Sheets[0]["A1"], other.Sheets[0]["B1"], other.Sheets[0]["B2"], other.Sheets[0]["A3"], other.Sheets[0]["C1"], other.Sheets[1]["A1"]) = ("a", 10, 20, "it's \u00E4", true, 4);
        other.Names.Set("Total", "=One!$B$2");
        foreach (var (folder, name, said) in new[] { ("C:\\No Such\\", "it's \u00E4.xlsx", "file:///C:/No%20Such/it%27s%20%C3%A4.xlsx"), ("", "near.xlsx", "near.xlsx") })
        {
            using var book = Workbook.Create("S");
            var sheet = book.Sheets[0];
            book.LinkOpener = _ => other;
            string Far(string place, string cell) => "'" + (folder + "[" + name + "]" + place).Replace("'", "''", StringComparison.Ordinal) + "'!" + cell;
            string[] formulas = [Far("One", "A1"), $"SUM({Far("One", "B1:B2")})", Far("One", "A3") + "&\"!\"", Far("My Sheet", "A1"), Far("One", "C1"), "'" + (folder + name).Replace("'", "''", StringComparison.Ordinal) + "'!Total"];
            for (var r = 0; r < formulas.Length; r++)
                sheet.SetFormula(r, 0, "=" + formulas[r]);
            book.Calculate();
            const string wanted = "=[1]One!A1 a | =SUM([1]One!B1:B2) 30 | =[1]One!A3&\"!\" it's \u00E4! | ='[1]My Sheet'!A1 4 | =[1]One!C1 TRUE | ";
            Is($"links to {name}", wanted + "=[1]!Total 20", Shown(book, 6));
            var file = Saved(book);
            var tables = Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "table" && Of(e, "print") == "false").ToList();
            Is($"what is kept of {name}", $"'{said}'#One 5; '{said}'#My Sheet 1", string.Join("; ", tables.Select(t => $"{Of(t, "name")} {t.Descendants().Count(e => Of(e, "value-type") != null)}")));
            using var again = Workbook.Open(file);
            // LibreOffice and Excel know no names of other files: the cells they stand for take their place.
            Is($"links to {name} from OpenDocument", wanted + "=[1]One!$B$2 20", Shown(again, 6));
            Is($"where {name} lies", $"{folder}{name} One,My Sheet", Sources(again));
            Is($"only the sheets of the workbook beside {name}", "S", string.Join(' ', again.Sheets.Select(s => s.Name)));
            again.Calculate();
            using var back = Workbook.Open(again.ToArray(WorkbookFormat.OpenXml));
            back.Calculate();
            Is($"links to {name} in Excel's file again", wanted + "=[1]One!$B$2 20", Shown(back, 6));
        }
        // LibreOffice's own words: a table of what it took from the file, behind the workbook's.
        const string kept = "<table:table table:name=\"'file:///C:/No%20Such/b.ods'#One\" table:print=\"false\" table:style-name=\"ta_extref\"><table:table-source xlink:type=\"simple\" xlink:href=\"file:///C:/No%20Such/b.ods\" table:table-name=\"One\" table:mode=\"copy-results-only\"/>"
            + "<table:table-column table:number-columns-repeated=\"2\"/><table:table-row><table:table-cell table:style-name=\"ce1\" office:value-type=\"string\"><text:p>far</text:p></table:table-cell><table:table-cell office:value-type=\"float\" office:value=\"6\"><text:p>6</text:p></table:table-cell></table:table-row></table:table>";
        using var libre = Workbook.Open(Book(Row(Formula("of:=['file:///C:/No%20Such/b.ods'#$One.B1]*2", 12)) + Row(Formula("of:=COUNTA(['file:///C:/No%20Such/b.ods'#$One.A1:.B1])", 2)), after: kept));
        libre.Calculate();
        Is("links of LibreOffice", "=[1]One!B1*2 12 | =COUNTA([1]One!A1:B1) 2", Shown(libre, 2));
        Is("the sheets beside them", "S", string.Join(' ', libre.Sheets.Select(s => s.Name)));
    }

    /// <summary>Addresses beside the file: a package tells them from within itself, a file of one piece from where it lies.</summary>
    void Beside(string folder)
    {
        const string link = "<table:table-cell office:value-type=\"string\"><text:p><text:a xlink:type=\"simple\" xlink:href=\"{0}\">x</text:a></text:p></table:table-cell>";
        static string Leads(Workbook book) => string.Join(' ', book.Sheets[0].Hyperlinks.Select(h => h.Address));
        using var packed = Workbook.Open(Book(Row(link.Replace("{0}", "../other.ods", StringComparison.Ordinal)) + Row(link.Replace("{0}", "../../up.ods", StringComparison.Ordinal))));
        Is("addresses in a package", "other.ods ../up.ods", Leads(packed));
        var path = Path.Combine(folder, "beside.fods");
        packed.Save(path);
        Is("addresses in one piece", "other.ods ../up.ods", string.Join(' ', XDocument.Load(path).Descendants().Where(e => e.Name.LocalName == "a").Select(e => Of(e, "href"))));
        using var flat = Workbook.Open(path);
        Is("addresses in one piece read again", "other.ods ../up.ods", Leads(flat));
        Is("addresses in a package again", "../other.ods ../../up.ods", string.Join(' ', Part(Saved(flat), "content.xml").Descendants().Where(e => e.Name.LocalName == "a").Select(e => Of(e, "href"))));
        File.Delete(path);
    }

    /// <summary>Cells of a sheet that is gone: Excel's binary files keep them, its others name none, or it does not open them.</summary>
    void Gone()
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        (sheet["A1"], sheet["A2"]) = (1, "#REF!A1");
        sheet.SetFormula("B1", "=#REF!+1");
        sheet.SetFormula("B2", "=SUM(#REF!)&\"#REF!A1\"");
        book.Names.Set("lost", "=#REF!");
        foreach (var typed in new[] { "=#REF!A1+1", "=SUM(#REF!$A$1:$B$2)" })
            Refused<FormatException>("typed " + typed, () => sheet.SetFormulaLocal("C1", typed));
        // What Excel shows of a file of .xlsb it saved right after the sheet was deleted.
        var said = Changed(book.ToArray(WorkbookFormat.OpenXml), "xl/worksheets/sheet1.xml", ("<f>#REF!+1</f>", "<f>#REF!A1+1</f>"), ("<f>SUM(#REF!)", "<f>SUM(#REF!$A$1:$B$2)"));
        using var shown = Workbook.Open(said);
        using var binary = Workbook.Open(shown.ToArray(WorkbookFormat.Binary));
        Is("cells of a lost sheet in .xlsb", "=#REF!A1+1 =SUM(#REF!$A$1:$B$2)&\"#REF!A1\" #REF!A1", $"{binary.Sheets[0].Formula("B1")} {binary.Sheets[0].Formula("B2")} {binary.Sheets[0]["A2"]}");
        using var again = Workbook.Open(binary.ToArray(WorkbookFormat.OpenXml));
        Is("cells of a lost sheet in .xlsx", "=#REF!+1 =SUM(#REF!)&\"#REF!A1\" #REF!A1", $"{again.Sheets[0].Formula("B1")} {again.Sheets[0].Formula("B2")} {again.Sheets[0]["A2"]}");
    }

    /// <summary>What Excel does not open a whole workbook for: each of these made it refuse the .xlsx copies of real files.</summary>
    void Opening()
    {
        static string Database(string name, string range, string more = "", string within = "") => $"<table:database-range table:name=\"{name}\" table:target-range-address=\"S.{range}\" {more}>{within}</table:database-range>";
        static string Tables(byte[] file) => string.Join(' ', Parts(file, "xl/tables/").Select(t => $"{Of(t, "name")} {Of(t, "ref")} {Of(t, "totalsRowCount") ?? "-"} {(t.Elements().Any(e => e.Name.LocalName == "autoFilter") ? "filter" : "-")}"));
        static IEnumerable<XElement> Parts(byte[] file, string folder)
        {
            using var package = new System.IO.Compression.ZipArchive(new MemoryStream(file));
            var names = package.Entries.Select(e => e.FullName).Where(n => n.StartsWith(folder, StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal)).Order(StringComparer.Ordinal).ToList();
            return names.ConvertAll(n => Part(file, n));
        }
        static string Filtered(byte[] file) => Part(file, "xl/worksheets/sheet1.xml").Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter ? Of(filter, "ref")! : "-";

        // A row of totals holds texts and formulas alone.
        const string footed = "calcext:contains-footer=\"true\"";
        var rows = Row(Cell("Name"), Cell("Sum")) + Row(Cell("a"), Number(1)) + Row(Cell("b"), Number(2));
        foreach (var (what, last, wanted) in new[] { ("a formula", Number(3, null, "=SUM([.B2:.B3])"), "Goods A1:B4 1 -"), ("a number", Number(3), "Goods A1:B4 - -") })
        {
            using var book = Workbook.Open(Book(rows + Row(Cell("all"), last), after: "<table:database-ranges>" + Database("Goods", "A1:S.B4", footed) + "</table:database-ranges>", generator: "MicrosoftOffice/16.0 MicrosoftExcel"));
            Is("a row of totals with " + what, wanted, Tables(book.ToArray(WorkbookFormat.OpenXml)));
        }

        // A sheet's own filter and a table do not share cells.
        using (var book = Workbook.Open(Book(rows, after: "<table:database-ranges>" + Database("__Anonymous_Sheet_DB__0", "A1:S.B3", "table:display-filter-buttons=\"true\"") + Database("Goods", "A1:S.B3") + "</table:database-ranges>")))
        {
            var file = book.ToArray(WorkbookFormat.OpenXml);
            Is("a filter and a table over the same cells", "A1:B3 | - Goods=S!$A$1:$B$3", $"{Filtered(file)} | {(Tables(file) is { Length: > 0 } tables ? tables : "-")} {string.Join(' ', book.Names.Where(n => n.Name == "Goods").Select(n => n.Name + n.Formula))}");
        }

        // Sparklines are the last of a sheet, behind rules that were put in before them.
        const string charts = "<calcext:sparkline-groups><calcext:sparkline-group calcext:type=\"column\"><calcext:sparklines><calcext:sparkline calcext:cell-address=\"S.C2\" calcext:data-range=\"S.B2:S.B3\"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups>";
        using (var book = Workbook.Open(Book(rows + charts)))
        {
            book.Sheets[0].SetValidation("A2:A3", DataValidation.List("a", "b"));
            Is("the last of a sheet with sparklines", "extLst", Part(book.ToArray(WorkbookFormat.OpenXml), "xl/worksheets/sheet1.xml").Elements().Last().Name.LocalName);
        }

        // One language or currency in each section of a format.
        using (var book = Workbook.Open(Book(Row(Number(1234.5, "c")), "<number:currency-style style:name=\"N1\" number:language=\"en\" number:country=\"US\"><number:currency-symbol number:language=\"de\" number:country=\"DE\">€</number:currency-symbol><number:text> </number:text>"
            + "<number:number number:decimal-places=\"2\" number:min-integer-digits=\"1\"/><number:text> </number:text><number:currency-symbol number:language=\"en\" number:country=\"US\">$</number:currency-symbol></number:currency-style>"
            + "<style:style style:name=\"c\" style:family=\"table-cell\" style:parent-style-name=\"Default\" style:data-style-name=\"N1\"/>")))
            Is("signs of two currencies in one format", 1, System.Text.RegularExpressions.Regex.Count(book.Sheets[0].Style(0, 0).NumberFormatCode, "\\[\\$"));

        // A workbook whose styles name no look for cells has pages all the same.
        using (var plain = Workbook.Create("S"))
        {
            plain.Sheets[0]["A1"] = "x";
            using var bare = Workbook.Open(Signed.SigningKit.Change(plain.ToArray(WorkbookFormat.OpenXml), ("/xl/styles.xml", bytes =>
            {
                var root = XElement.Load(new MemoryStream(bytes!));
                root.Elements().First(e => e.Name.LocalName == "cellXfs").Remove();
                return System.Text.Encoding.UTF8.GetBytes(root.ToString());
            })));
            Is("pages of a workbook without looks", 1, bare.Pages().Count);
        }
    }

    /// <summary>Links and pictures beside a text or a deck: told from within a package, and from where a file of one piece lies.</summary>
    void Linking()
    {
        static string Leads(XElement root) => string.Join(' ', root.Descendants().Where(e => e.Name.LocalName == "a").Select(e => Of(e, "href")));
        const string link = "<text:p>see <text:a xlink:type=\"simple\" xlink:href=\"notes.txt\">this</text:a> and <text:a xlink:type=\"simple\" xlink:href=\"../up.txt\">that</text:a></text:p>";
        static byte[] Flat(string type, string body) => System.Text.Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Known} xmlns:presentation=\"{Open}presentation:1.0\" office:version=\"1.3\" "
            + $"office:mimetype=\"application/vnd.oasis.opendocument.{type}\"><office:styles/><office:automatic-styles><style:page-layout style:name=\"P\"/></office:automatic-styles><office:master-styles><style:master-page style:name=\"M\" style:page-layout-name=\"P\"/></office:master-styles><office:body>{body}</office:body></office:document>");
        using (var text = WordDocument.Open(Flat("text", $"<office:text>{link}</office:text>")))
        {
            Is("links of a text in one piece", "notes.txt ../up.txt", string.Join(' ', text.LinksOf(text.Beginning!.Value).Select(l => l.Target)));
            var packed = text.ToArray(WordFormat.OpenDocument);
            Is("the same in a package", "../notes.txt ../../up.txt", Leads(Part(packed, "content.xml")));
            using var again = WordDocument.Open(packed);
            Is("and read from it", "notes.txt ../up.txt", string.Join(' ', again.LinksOf(again.Beginning!.Value).Select(l => l.Target)));
        }
        using var deck = PresentationDocument.Open(Flat("presentation", $"<office:presentation><draw:page draw:name=\"p\" draw:master-page-name=\"M\"><draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"9cm\" svg:height=\"2cm\"><draw:text-box>{link}</draw:text-box></draw:frame></draw:page></office:presentation>"));
        Is("links of a deck in one piece, in a package", "../notes.txt ../../up.txt", Leads(Part(deck.ToArray(PresentationFormat.OpenDocument), "content.xml")));
    }

    /// <summary>Merged ranges that share cells: kept as the file says them, one where they are saved for Excel.</summary>
    void Crossing()
    {
        const string wide = "<table:table-cell table:number-columns-spanned=\"2\" table:number-rows-spanned=\"2\" office:value-type=\"string\"><text:p>a</text:p></table:table-cell>",
            under = "<table:table-cell table:number-columns-spanned=\"2\" table:number-rows-spanned=\"2\" office:value-type=\"string\"><text:p>b</text:p></table:table-cell>";
        using var book = Workbook.Open(Book(Row(wide, "<table:covered-table-cell/>", Cell("c")) + Row("<table:covered-table-cell/>", under, Cell("d")) + Row(Cell("e"), Cell("f"), Cell("g"))));
        static string Ranges(Workbook book) => string.Join(' ', book.Sheets[0].MergedRanges.Select(r => r.ToString()).Order(StringComparer.Ordinal));
        Is("merged ranges that share cells", "A1:B2 B2:C3", Ranges(book));
        foreach (var (format, wanted) in new[] { (WorkbookFormat.OpenXml, "A1:C3"), (WorkbookFormat.Binary, "A1:C3"), (WorkbookFormat.Excel97, "A1:C3") })
        {
            using var again = Workbook.Open(book.ToArray(format));
            Is($"merged ranges that share cells in {format}", wanted, Ranges(again));
        }
    }
}
