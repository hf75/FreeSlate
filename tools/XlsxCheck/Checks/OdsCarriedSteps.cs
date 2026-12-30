using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Drawing;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What a workbook comes to in a file of OpenDocument, in the words LibreOffice has for it (which were read from files it wrote
/// itself), what is read of such words again, and what becomes of them where a file is changed in place.
/// </summary>
public sealed partial class OdsCarriedSteps : SmallSteps
{
    public override string Name => "odfcarried";

    public override void Run(string folder)
    {
        Letters();
        Settings();
        Names();
        Records();
        Pages();
        Notes();
        Formats();
        Lists();
        Rules();
        Signs();
        Entries();
        Standing();
        Reach();
        Joined();
        Beside();
        Uncounted();
        Ends();
        Concealed();
        Papers();
        Banded();
        Called();
        Beneath();
        Headless();
        Little();
        Elsewhere();
        Keys();
        Usual();
        Kept();
        Days();
        Links();
        Leading();
        Blanks();
        Unseen();
        Locked();
        Spread();
        Corners();
        Fewer();
        Based();
        Taken();
        Ruled();
        Crossing();
        Afar();
        Beside(folder);
        Gone();
        Opening();
        Linking();
    }

    const string Open = "urn:oasis:names:tc:opendocument:xmlns:";
    const string Known = $"xmlns:office=\"{Open}office:1.0\" xmlns:style=\"{Open}style:1.0\" xmlns:text=\"{Open}text:1.0\" xmlns:table=\"{Open}table:1.0\" xmlns:fo=\"{Open}xsl-fo-compatible:1.0\" xmlns:svg=\"{Open}svg-compatible:1.0\" "
        + $"xmlns:number=\"{Open}datastyle:1.0\" xmlns:meta=\"{Open}meta:1.0\" xmlns:of=\"{Open}of:1.2\" xmlns:draw=\"{Open}drawing:1.0\" xmlns:config=\"{Open}config:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" "
        + "xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" xmlns:ooo=\"http://openoffice.org/2004/office\"";

    /// <summary>The parts of a file as a program writes it: its styles, what stands before and behind its one table S, what it says of itself, its settings, its pages.</summary>
    static byte[] Book(string rows, string styles = "", string common = "", string before = "", string after = "", string meta = "", string? settings = null, string generator = "LibreOffice/26.8", string columns = "<table:table-column table:number-columns-repeated=\"4\"/>",
        string pages = "")
    {
        using var stream = new MemoryStream();
        using (var package = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            void Add(string name, string text)
            {
                using var part = package.CreateEntry(name, name == "mimetype" ? CompressionLevel.NoCompression : CompressionLevel.Optimal).Open();
                part.Write(Encoding.UTF8.GetBytes(text));
            }
            static string Part(string root, string content) => $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:{root} {Known} office:version=\"1.3\">{content}</office:{root}>";
            Add("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
            Add("META-INF/manifest.xml", "<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"><manifest:file-entry manifest:full-path=\"/\" manifest:media-type=\"application/vnd.oasis.opendocument.spreadsheet\"/>"
                + string.Concat(new[] { "content.xml", "styles.xml", "meta.xml" }.Append(settings != null ? "settings.xml" : null).OfType<string>().Select(n => $"<manifest:file-entry manifest:full-path=\"{n}\" manifest:media-type=\"text/xml\"/>")) + "</manifest:manifest>");
            Add("content.xml", Part("document-content", $"<office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet>{before}<table:table table:name=\"S\">{columns}{rows}</table:table>{after}</office:spreadsheet></office:body>"));
            Add("styles.xml", Part("document-styles", $"<office:styles><style:default-style style:family=\"table-cell\"><style:text-properties fo:font-size=\"10pt\"/></style:default-style><style:style style:name=\"Default\" style:family=\"table-cell\"/>{common}</office:styles>{pages}"));
            Add("meta.xml", Part("document-meta", $"<office:meta><meta:generator>{generator}</meta:generator>{meta}</office:meta>"));
            if (settings != null)
                Add("settings.xml", Part("document-settings", $"<office:settings>{settings}</office:settings>"));
        }
        return stream.ToArray();
    }

    static string Row(params string[] cells) => $"<table:table-row>{string.Concat(cells)}</table:table-row>";

    static string Cell(string text, string? look = null, string more = "") =>
        $"<table:table-cell{(look == null ? "" : $" table:style-name=\"{look}\"")} office:value-type=\"string\">{more}<text:p>{text}</text:p></table:table-cell>";

    static string Number(double value, string? look = null, string? formula = null) =>
        $"<table:table-cell{(look == null ? "" : $" table:style-name=\"{look}\"")}{(formula == null ? "" : $" table:formula=\"of:{formula}\"")} office:value-type=\"float\" office:value=\"{value.ToString("R", CultureInfo.InvariantCulture)}\"/>";

    static string Style(string name, string text, string parent = "Default", string cell = "") => $"<style:style style:name=\"{name}\" style:family=\"table-cell\" style:parent-style-name=\"{parent}\">{(cell.Length > 0 ? $"<style:table-cell-properties {cell}/>" : "")}<style:text-properties {text}/></style:style>";

    /// <summary>The workbook as such a file: in place where it was read from one, else a new one.</summary>
    static byte[] Saved(Workbook book) => book.ToArray(WorkbookFormat.OpenDocument);

    static XElement Part(byte[] file, string name)
    {
        using var package = new ZipArchive(new MemoryStream(file));
        using var part = package.GetEntry(name)!.Open();
        return XDocument.Load(part, LoadOptions.PreserveWhitespace).Root!;
    }

    static string? Of(XElement? element, string name) => (string?)element?.Attributes().FirstOrDefault(a => a.Name.LocalName == name);

    /// <summary>What the style of a cell of the first table says of its letters, its own words and no others.</summary>
    static string Said(byte[] file, int row, int column, params string[] names)
    {
        var content = Part(file, "content.xml");
        var cell = content.Descendants().First(e => e.Name.LocalName == "table").Elements().Where(e => e.Name.LocalName == "table-row").ElementAt(row).Elements().ElementAt(column);
        var style = content.Descendants().FirstOrDefault(e => e.Name.LocalName == "style" && Of(e, "name") == Of(cell, "style-name"));
        var text = style?.Elements().FirstOrDefault(e => e.Name.LocalName == "text-properties");
        return string.Join(' ', names.Select(n => Of(text, n) ?? "-"));
    }

    /// <summary>What the letters of a cell are colored: "auto", or red, green and blue.</summary>
    static string Color(Workbook book, int row, int column) => Color(book, book.Sheets[0].Style(row, column).Font.Color);

    static string Color(Workbook book, StyleColor? color) => color is not { Kind: not ColorKind.Automatic } said ? "auto" : "#" + ((book.Styles.Resolve(said) ?? 0) & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

    static string Colors(Workbook book, int count) => string.Join(' ', Enumerable.Range(0, count).Select(c => Color(book, 0, c)));

    /// <summary>Letters whose color is left to the program, which are white on a dark cell in LibreOffice, and those that are given one.</summary>
    void Letters()
    {
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            foreach (var (cell, color) in new (string, StyleColor)[] { ("A1", StyleColor.Automatic), ("B1", StyleColor.FromRgb(0xFF0000)), ("C1", StyleColor.FromRgb(0)) })
            {
                sheet[cell] = "x";
                sheet.Format(cell, new FormatChange { FontColor = color, Bold = true });
            }
            var file = Saved(book);
            Is("letters left to the program", "#000000 true", Said(file, 0, 0, "color", "use-window-font-color"));
            // The style all cells are built on gives them black already.
            Is("letters given a color", "#FF0000 - - -", Said(file, 0, 1, "color", "use-window-font-color") + " " + Said(file, 0, 2, "color", "use-window-font-color"));
            using var again = Workbook.Open(file);
            Is("letters read again", "auto #FF0000 #000000", Colors(again, 3));
        }
        // In a style the word wins over a color beside it, and either over what the style it is built on says.
        var styles = Style("red", "fo:color=\"#ff0000\"") + Style("free", "style:use-window-font-color=\"true\"", "Red") + Style("both", "fo:color=\"#00ff00\" style:use-window-font-color=\"true\"") + Style("given", "fo:color=\"#0000ff\"", "Free") + Style("left", "fo:font-weight=\"bold\"", "Red");
        var common = Style("Red", "fo:color=\"#ff0000\"") + Style("Free", "style:use-window-font-color=\"true\"");
        var other = Book(Row(Cell("a", "red"), Cell("b", "free"), Cell("c", "both"), Cell("d", "given"), Cell("e", "left")), styles, common);
        using (var book = Workbook.Open(other))
        {
            Is("colors of LibreOffice", "#FF0000 auto auto #0000FF #FF0000", Colors(book, 5));
            var sheet = book.Sheets[0];
            // Red to automatic, automatic to black, automatic to red, and what stays.
            sheet.Format("A1", new FormatChange { FontColor = StyleColor.Automatic });
            sheet.Format("B1", new FormatChange { FontColor = StyleColor.FromRgb(0) });
            sheet.Format("C1", new FormatChange { FontColor = StyleColor.FromRgb(0xFF0000) });
            sheet.Format("E1", new FormatChange { FontColor = StyleColor.Automatic });
            var file = Saved(book);
            Is("colors changed in place", "- true|#000000 -|#FF0000 -|#0000ff -|- true", string.Join('|', Enumerable.Range(0, 5).Select(c => Said(file, 0, c, "color", "use-window-font-color"))));
            using var again = Workbook.Open(file);
            Is("colors changed in place, read again", "auto #000000 #FF0000 #0000FF auto", Colors(again, 5));
        }
    }

    static string Item(string name, string type, string value) => $"<config:config-item config:name=\"{name}\" config:type=\"{type}\">{value}</config:config-item>";

    static string Set(string name, string items) => $"<config:config-item-set config:name=\"ooo:{name}\">{items}</config:config-item-set>";

    static string Setting(byte[] file, string name) => string.Join(',', Part(file, "settings.xml").Descendants().Where(e => Of(e, "name") == name && e.Name.LocalName == "config-item").Select(e => e.Value));

    /// <summary>How the workbook calculates and is to be opened.</summary>
    void Settings()
    {
        static string Told(Workbook book) => $"{book.CalculationMode} {book.ReadOnlyRecommended} {book.PrecisionAsDisplayed} {book.Iterate} {book.MaxIterations} {book.MaxChange.ToString(CultureInfo.InvariantCulture)}";
        using (var book = Workbook.Create("S"))
        {
            book.Sheets[0]["A1"] = 1;
            var plain = Saved(book);
            // LibreOffice's ADDRESS and INDIRECT speak of cells as Excel's do by this.
            Is("settings of a usual workbook", "2 - - - 0", $"{Setting(plain, "SyntaxStringRef")} {(Setting(plain, "AutoCalculate") is { Length: > 0 } auto ? auto : "-")} {(Setting(plain, "LoadReadonly") is { Length: > 0 } only ? only : "-")} "
                + $"{Of(Part(plain, "content.xml").Descendants().First(e => e.Name.LocalName == "calculation-settings"), "precision-as-shown") ?? "-"} {Part(plain, "content.xml").Descendants().Count(e => e.Name.LocalName == "iteration")}");
            (book.CalculationMode, book.ReadOnlyRecommended, book.PrecisionAsDisplayed, book.MaxIterations, book.MaxChange) = (CalculationMode.Manual, true, true, 50, 0.01);
            var file = Saved(book);
            Is("settings of LibreOffice", "false true", Setting(file, "AutoCalculate") + " " + Setting(file, "LoadReadonly"));
            using var again = Workbook.Open(file);
            Is("settings read again", "Manual True True False 50 0.01", Told(again));
        }
        // Changed in place, in a file that has settings, in one that has none, and in one with others.
        foreach (var (what, settings) in new[] { ("with", Set("view-settings", Item("VisibleAreaTop", "int", "7")) + Set("configuration-settings", Item("AutoCalculate", "boolean", "true") + Item("SyntaxStringRef", "short", "7"))), ("without", null), ("with others", Set("other", Item("X", "int", "1"))) })
        {
            using var book = Workbook.Open(Book(Row(Number(1)), settings: settings));
            Is("settings of a file " + what, "Automatic False", $"{book.CalculationMode} {book.ReadOnlyRecommended}");
            (book.CalculationMode, book.ReadOnlyRecommended) = (CalculationMode.Manual, true);
            var file = Saved(book);
            Is("settings changed in a file " + what, what == "with" ? "false true 7 7" : what == "without" ? "false true  " : "false true  1", $"{Setting(file, "AutoCalculate")} {Setting(file, "LoadReadonly")} {Setting(file, "SyntaxStringRef")} {Setting(file, what == "with" ? "VisibleAreaTop" : "X")}".TrimEnd() + (what == "without" ? "  " : ""));
            using var again = Workbook.Open(file);
            Is("settings changed, read again " + what, "Manual True", $"{again.CalculationMode} {again.ReadOnlyRecommended}");
            (again.CalculationMode, again.ReadOnlyRecommended) = (CalculationMode.Automatic, false);
            using var back = Workbook.Open(Saved(again));
            Is("settings as they were " + what, "Automatic False", $"{back.CalculationMode} {back.ReadOnlyRecommended}");
        }
        // Where it calculates with what cells show, LibreOffice keeps what was typed.
        var two = "<number:number-style style:name=\"N2\"><number:number number:decimal-places=\"2\" number:min-decimal-places=\"2\" number:min-integer-digits=\"1\"/></number:number-style><style:style style:name=\"two\" style:family=\"table-cell\" style:data-style-name=\"N2\"/>";
        using (var book = Workbook.Open(Book(Row(Number(1.239, "two"), Number(2.48, formula: "=[.A1]*2")), two, before: "<table:calculation-settings table:precision-as-shown=\"true\"/>")))
        {
            book.Calculate();
            Is("calculated with what cells show", "1.24 2.48", string.Create(CultureInfo.InvariantCulture, $"{book.Sheets[0]["A1"].Number} {book.Sheets[0]["B1"].Number}"));
            book.Sheets[0]["C1"] = 5;
            Is("what was typed stays", "1.239", Of(Part(Saved(book), "content.xml").Descendants().First(e => e.Name.LocalName == "table-cell"), "value"));
        }
    }

    /// <summary>Names no list shows.</summary>
    void Names()
    {
        static string Told(Workbook book) => string.Join("; ", book.Names.OrderBy(n => n.Name, StringComparer.Ordinal).Select(n => $"{n.Name}{(n.Hidden ? "*" : "")} {n.Formula}"));
        static string Words(byte[] file) => string.Join("; ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName is "named-range" or "named-expression").OrderBy(e => Of(e, "name"), StringComparer.Ordinal)
            .Select(e => $"{Of(e, "name")} {e.Name.LocalName[6..]} {Of(e, "cell-range-address") ?? Of(e, "expression")} {Of(e, "range-usable-as") ?? "-"} {Of(e, "hidden") ?? "-"}"));
        using (var book = Workbook.Create("S"))
        {
            book.Names.Set("cells", "=S!$A$1:$A$2").Hidden = true;
            book.Names.Set("sum", "=SUM(S!$A$1:$A$2)").Hidden = true;
            book.Names.Set("seen", "=S!$B$1");
            var file = Saved(book);
            Is("hidden names", "cells expression of:=[$S.$A$1:.$A$2] - true; seen range $S.$B$1 - -; sum expression of:=SUM([$S.$A$1:.$A$2]) - true", Words(file));
            using var again = Workbook.Open(file);
            Is("hidden names read again", Told(book), Told(again));
        }
        const string names = "<table:named-expressions><table:named-range table:name=\"a\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$A$1\" table:range-usable-as=\"hidden\"/>"
            + "<table:named-range table:name=\"b\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$B$1\" table:range-usable-as=\"filter hidden\"/><table:named-expression table:name=\"c\" table:base-cell-address=\"$S.$A$1\" table:expression=\"[$S.$C$1]+1\" loext:hidden=\"true\"/>"
            + "<table:named-range table:name=\"d\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$D$1\" table:range-usable-as=\"print-range\"/></table:named-expressions>";
        using (var book = Workbook.Open(Book(Row(Number(1), Number(2), Number(3), Number(4)), after: names)))
        {
            Is("hidden names of LibreOffice", "a* =S!$A$1; b* =S!$B$1; c* =S!$C$1+1; d =S!$D$1", Told(book));
            book.Names["b"]!.Hidden = false;
            book.Names["c"]!.Hidden = false;
            book.Names["d"]!.Hidden = true;
            var file = Saved(book);
            Is("hidden names changed in place", "a range $S.$A$1 hidden -; b range $S.$B$1 filter -; c expression of:=[$S.$C$1]+1 - -; d expression of:=[$S.$D$1] - true", Words(file));
            using var again = Workbook.Open(file);
            Is("hidden names changed, read again", Told(book), Told(again));
        }
    }

    /// <summary>What the file says of itself.</summary>
    void Records()
    {
        static string Told(byte[] file) => string.Join("; ", Part(file, "meta.xml").Elements().First().Elements().Where(e => e.Name.LocalName != "generator").Select(e => $"{(Of(e, "name") is { } name ? name : e.Name.LocalName)}={e.Value}"));
        using var book = Workbook.Create("S");
        book.SetProperties(new DocumentProperties { Title = "One", Subject = "Two", Author = "First", Keywords = "a, b", Comments = "Some", Category = "Kind", Company = "Firm", Manager = "Head", Created = new DateTime(2024, 5, 6, 7, 8, 9, DateTimeKind.Utc) });
        // What Excel says beside it: who saved it last, when it was printed, how often and how long it was worked at.
        using var made = Workbook.Open(Beside(book.ToArray(), "docProps/core.xml", "</cp:coreProperties>", "<cp:lastModifiedBy>Last</cp:lastModifiedBy><cp:revision>4</cp:revision><cp:lastPrinted>2024-06-01T10:00:00Z</cp:lastPrinted><dc:language>de-DE</dc:language></cp:coreProperties>"));
        var file = Saved(made);
        const string wanted = "title=One; subject=Two; description=Some; keyword=a; keyword=b; initial-creator=First; creator=Last; creation-date=2024-05-06T07:08:09; print-date=2024-06-01T10:00:00; language=de-DE; editing-cycles=4; Category=Kind; Company=Firm; Manager=Head";
        Is("what the file says of itself", wanted, Told(file));
        using var again = Workbook.Open(file);
        Is("properties read again", "One Two First a, b Some Kind Firm Head 0", $"{again.Properties.Title} {again.Properties.Subject} {again.Properties.Author} {again.Properties.Keywords} {again.Properties.Comments} {again.Properties.Category} {again.Properties.Company} {again.Properties.Manager} {again.CustomProperties.Count}");
        using var other = Workbook.Open(again.ToArray());
        Is("what the file says of itself, by way of .xlsx", wanted, Told(Saved(other)));
        // In place only what was changed is another.
        again.SetProperties(new DocumentProperties { Title = "Three", Category = "Sort" });
        Is("properties changed in place", wanted.Replace("title=One", "title=Three", StringComparison.Ordinal).Replace("Category=Kind", "Category=Sort", StringComparison.Ordinal), Told(Saved(again)));
        made.RemovesPersonalInformation = true;
        Is("without who worked on it", "title=One; subject=Two; description=Some; keyword=a; keyword=b; creation-date=2024-05-06T07:08:09; print-date=2024-06-01T10:00:00; language=de-DE; editing-cycles=4; Category=Kind", Told(Saved(made)));
    }

    /// <summary>A workbook with something put into a part in place of a word of its end.</summary>
    static byte[] Beside(byte[] file, string part, string end, string text)
    {
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            var entry = package.GetEntry(part)!;
            string markup;
            using (var reader = new StreamReader(entry.Open()))
                markup = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(package.CreateEntry(part).Open());
            writer.Write(markup.Replace(end, text, StringComparison.Ordinal));
        }
        return stream.ToArray();
    }

    /// <summary>Notes: where their boxes lie, how they look and how their letters do.</summary>
    void Notes()
    {
        static string Box(Workbook book, string cell)
        {
            var box = book.Sheets[0].NoteBox(cell)!;
            return string.Create(CultureInfo.InvariantCulture, $"{box.Left:0.##} {box.Top:0.##} {box.Width:0.##} {box.Height:0.##} {box.Fill?.ToHex() ?? "-"} {box.Line?.ToHex() ?? "-"} {box.LineWidth:0.##} {box.LineDash ?? "-"} {box.HasShadow} {box.HorizontalAlignment} {box.VerticalAlignment} {(box.Margins is var (left, top, right, bottom) ? string.Create(CultureInfo.InvariantCulture, $"{left:0.##},{top:0.##},{right:0.##},{bottom:0.##}") : "-")}");
        }
        // Which piece a line's end belongs to does not matter, nor whether black is said.
        static string Runs(Workbook book, int row, int column) => string.Join("|", book.Sheets[0].NoteRuns(row, column).Select(r => string.Create(CultureInfo.InvariantCulture, $"{r.Text.Trim('\n')}:{r.Font.Name} {r.Font.Size}{(r.Font.Bold ? " b" : "")}{(r.Font.Italic ? " i" : "")} {Color(book, r.Font.Color).Replace("#000000", "auto", StringComparison.Ordinal)}")));
        static XElement Annotation(byte[] file, int index) => Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "annotation").ElementAt(index);
        static string Place(XElement note) => $"{Of(note, "x") ?? "-"} {Of(note, "y") ?? "-"} {Of(note, "width") ?? "-"} {Of(note, "height") ?? "-"}";
        static string Look(byte[] file, XElement note, params string[] names)
        {
            var style = Part(file, "content.xml").Descendants().First(e => e.Name.LocalName == "style" && Of(e, "name") == Of(note, "style-name"));
            var said = style.Elements().SelectMany(e => e.Attributes()).ToList();
            return string.Join(' ', names.Select(n => said.Find(a => a.Name.LocalName == n)?.Value ?? "-"));
        }
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            sheet["A1"] = 1;
            sheet.SetNote("B2", "One two\n three", "Me");
            sheet.FormatNoteText(1, 1, 4, 3, new FormatChange { Bold = false, Italic = true, FontColor = StyleColor.FromRgb(0xFF0000), FontSize = 12 });
            var box = sheet.NoteBox("B2")!;
            box.Place(150, 30, 90, 45);
            (box.Fill, box.Line, box.LineWidth, box.LineDash, box.HasShadow, box.HorizontalAlignment, box.VerticalAlignment, box.Margins) = (new RgbColor(0, 1, 0), new RgbColor(0, 0, 1), 3, "dash", true, HorizontalAlignment.Center, VerticalAlignment.Bottom, (1, 2, 3, 4));
            sheet.SetNote("D9", "Plain", "Me");
            var file = Saved(book);
            var note = Annotation(file, 0);
            Is("a note's place", "150pt 30pt 90pt 45pt", Place(note));
            Is("a note's look", "dash 3pt #0000ff solid #00ff00 visible bottom 1pt 2pt 3pt 4pt", Look(file, note, "stroke", "stroke-width", "stroke-color", "fill", "fill-color", "shadow", "textarea-vertical-align", "padding-left", "padding-top", "padding-right", "padding-bottom"));
            Is("a note's letters", "One two| three", string.Join('|', note.Elements().Where(e => e.Name.LocalName == "p").Select(p => string.Concat(p.DescendantNodes().Select(n => n is XText t ? t.Value : n is XElement { Name.LocalName: "s" } ? " " : "")))));
            using var again = Workbook.Open(file);
            Is("a note's box read again", Box(book, "B2"), Box(again, "B2"));
            Is("a note's letters read again", Runs(book, 1, 1), Runs(again, 1, 1));
            Is("a new note's look", "solid 0.75pt #000000 solid #ffffe1 hidden top - - - -", Look(file, Annotation(file, 1), "stroke", "stroke-width", "stroke-color", "fill", "fill-color", "shadow", "textarea-vertical-align", "padding-left", "padding-top", "padding-right", "padding-bottom"));
        }
        // Files of LibreOffice: what a note does not say its style of notes does, the file's own or the program's.
        const string letters = "<style:style style:name=\"T1\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\" fo:color=\"#0000ff\"/></style:style><style:style style:name=\"P1\" style:family=\"paragraph\"><style:paragraph-properties fo:text-align=\"center\"/><style:text-properties fo:font-size=\"8pt\"/></style:style>"
            + "<style:style style:name=\"gr1\" style:family=\"graphic\"><style:graphic-properties draw:fill-color=\"#ffff00\" draw:shadow=\"hidden\"/></style:style>";
        const string place = "svg:x=\"144pt\" svg:y=\"15pt\" svg:width=\"72pt\" svg:height=\"36pt\"";
        static string Note(string more, string text, string head = "") => $"<office:annotation {more}>{head}{text}</office:annotation>";
        const string words = "<text:p text:style-name=\"P1\"><text:span text:style-name=\"T1\">bold</text:span> and plain</text:p><text:p>second</text:p>";
        var rows = Row(Cell("a", more: Note($"draw:style-name=\"gr1\" {place} draw:caption-point-x=\"-10pt\" draw:caption-point-y=\"-5pt\"", words, "<dc:creator>Me</dc:creator><dc:date>2024-05-06T00:00:00</dc:date>")), Cell("b", more: Note("office:display=\"true\"", "<text:p>no place</text:p>")));
        const string styled = "<style:style style:name=\"Note\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"solid\" svg:stroke-color=\"#ff0000\" svg:stroke-width=\"2pt\" draw:fill=\"solid\" draw:fill-color=\"#00ffff\" draw:shadow=\"hidden\" fo:padding=\"5pt\"/><style:text-properties fo:font-family=\"Arial\" fo:font-size=\"7pt\"/></style:style>";
        using (var book = Workbook.Open(Book(rows, letters)))
        {
            // Whether it has a shadow says only the style all notes have in common, or the program: its own word does not count.
            Is("a note of LibreOffice", "144 15 72 36 #ffff00 #3465a4 0.75 - True Center Top -", Box(book, "A1"));
            Is("its letters", "bold:Liberation Sans 8 b #0000FF| and plain:Liberation Sans 8 auto|second:Liberation Sans 10 auto", Runs(book, 0, 0));
            Is("a note that says nothing", "#ffffc0 #3465a4 0.75 - True Left Top -", string.Join(' ', Box(book, "B1").Split(' ')[4..]));
        }
        using (var book = Workbook.Open(Book(rows, letters, styled)))
        {
            Is("a note with the file's style", "#ffff00 #ff0000 2 - False Center Top 5,5,5,5", string.Join(' ', Box(book, "A1").Split(' ')[4..]));
            Is("its letters with the file's style", "bold:Arial 8 b #0000FF", Runs(book, 0, 0).Split('|')[0]);
        }
        // In place: the box goes with its cell, one without a place stays without, and nothing else is touched.
        var original = Book(rows, letters);
        using (var book = Workbook.Open(original))
        {
            book.Sheets[0].InsertRows(0, 2);
            var file = Saved(book);
            Is("a note's place after rows were put in", "144pt 40.5pt 72pt 36pt -10pt", Place(Annotation(file, 0)) + " " + Of(Annotation(file, 0), "caption-point-x"));
            Is("no place after rows were put in", "- - - -", Place(Annotation(file, 1)));
            using var again = Workbook.Open(file);
            Is("the box after rows were put in", Box(book, "A3"), Box(again, "A3"));
        }
        using (var book = Workbook.Open(original))
        {
            book.Sheets[0]["C1"] = 1;
            var file = Saved(book);
            Is("notes nobody changed", string.Concat(Enumerable.Range(0, 2).Select(i => Annotation(original, i).ToString(SaveOptions.DisableFormatting))), string.Concat(Enumerable.Range(0, 2).Select(i => Annotation(file, i).ToString(SaveOptions.DisableFormatting))));
            book.Sheets[0].NoteBox("A1")!.Fill = new RgbColor(1, 0, 0);
            book.Sheets[0].NoteBox("B1")!.Place(300, 100, 80, 40);
            book.Sheets[0].FormatNoteText(0, 0, 0, 4, new FormatChange { Italic = true });
            file = Saved(book);
            Is("a note's color changed in place", "#ff0000 hidden - 144pt 15pt 72pt 36pt", Look(file, Annotation(file, 0), "fill-color", "shadow", "stroke") + " " + Place(Annotation(file, 0)));
            Is("a note moved in place", "300pt 100pt 80pt 40pt", string.Join(' ', Place(Annotation(file, 1)).Split(' ').Select(p => Math.Round(double.Parse(p[..^2], CultureInfo.InvariantCulture)).ToString(CultureInfo.InvariantCulture) + "pt")));
            Is("what else the note says", "Me 2024-05-06T00:00:00", string.Join(' ', Annotation(file, 0).Elements().Where(e => e.Name.LocalName is "creator" or "date").Select(e => e.Value)));
            using var again = Workbook.Open(file);
            Is("letters changed in place", Runs(book, 0, 0), Runs(again, 0, 0));
            Is("boxes changed in place", Box(book, "A1") + "; " + Box(book, "B1"), Box(again, "A1") + "; " + Box(again, "B1"));
        }
        // A new note beside those of LibreOffice.
        using (var book = Workbook.Open(original))
        {
            book.Sheets[0].SetNote("D4", "new", "Me");
            using var again = Workbook.Open(Saved(book));
            Is("a new note in place", Box(book, "D4") + Runs(book, 3, 3), Box(again, "D4") + Runs(again, 3, 3));
        }
        // A box that says of itself that it does not show.
        using (var book = Workbook.Create("S"))
        {
            book.Sheets[0].SetNote("A1", "hidden");
            using var made = Workbook.Open(Beside(book.ToArray(), "xl/drawings/vmlDrawing1.vml", "</x:ClientData>", "<x:Visible>False</x:Visible></x:ClientData>"));
            Is("a note that says it is not shown", "False", $"{made.Sheets[0].Notes[0].Visible}");
        }
    }

    /// <summary>
    /// Number formats: the room of signs, places that stay blank, currencies, fractions, texts among decimals, other digits and calendars in the words LibreOffice has for
    /// them, and as the same codes read again.
    /// </summary>
    void Formats()
    {
        static string Short(XElement style)
        {
            static string Say(XElement e) => e.Name.LocalName + string.Concat(e.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("name" or "volatile")).Select(a => $" {a.Name.LocalName}={a.Value.Replace(' ', '~')}"))
                + (e.HasElements ? $"<{string.Join(' ', e.Elements().Select(Say))}>" : e.Value.Length > 0 ? $":{e.Value.Replace(' ', '~')}" : "");
            return string.Join(' ', style.Attributes().Where(a => a.Name.LocalName != "name").Select(a => $"{a.Name.LocalName}={a.Value}").Concat(style.Elements().Select(Say)));
        }
        (string Kind, string Style, string Again) Through(string code, double value = 1234.5)
        {
            using var book = Workbook.Create("S");
            book.Sheets[0]["A1"] = value;
            book.Sheets[0].Format("A1", new FormatChange { NumberFormat = code });
            var file = Saved(book);
            using var again = Workbook.Open(file);
            var type = Part(file, "content.xml").Descendants().First(e => e.Name.LocalName == "table-cell").Attributes().First(a => a.Name.LocalName == "value-type").Value;
            // The last one is the cell's; the one before it that of a cell without a format.
            var style = Part(file, "styles.xml").Descendants().Concat(Part(file, "content.xml").Descendants()).Last(e => e.Name.NamespaceName == Open + "datastyle:1.0" && e.Attributes().Any(a => a.Name.LocalName == "name"));
            return (type + " " + style.Name.LocalName, Short(style), again.Sheets[0].Style(0, 0).NumberFormatCode);
        }
        foreach (var (code, kind, style, read) in new (string, string, string, string?)[]
        {
            // The room of a sign: as many blanks as LibreOffice takes for it, and where they begin.
            ("0_)_0_._%", "float number-style", "number decimal-places=0 min-decimal-places=0 min-integer-digits=1 text blank-width-char=)_01_.3_%4:~~~~~~~", null),
            ("0_-0", "float number-style", "number decimal-places=0 min-decimal-places=0 min-integer-digits=2<embedded-text position=1 blank-width-char=-:~>", null),
            // Places that stay blank, before the decimal sign and behind it.
            ("??", "float number-style", "number decimal-places=0 min-decimal-places=0 min-integer-digits=0 max-blank-integer-digits=2", null),
            ("0.0??", "float number-style", "number decimal-places=3 min-decimal-places=1 decimal-replacement=~ min-integer-digits=1", null),
            ("0.##", "float number-style", "number decimal-places=2 min-decimal-places=0 decimal-replacement= min-integer-digits=1", null),
            ("0.0\"a\"0\"b\"", "float number-style", "number decimal-places=2 min-decimal-places=2 min-integer-digits=1<embedded-text position=-2:a> text:b", null),
            // Currencies: the language goes with the sign; the euro of no country has none.
            ("[$€-407]\\ 0.00", "currency currency-style", "currency-symbol language=de country=DE:€ text:~ number decimal-places=2 min-decimal-places=2 min-integer-digits=1", "[$€-407]\" \"0.00"),
            ("0\\ [$€-2]", "currency currency-style", "number decimal-places=0 min-decimal-places=0 min-integer-digits=1 text:~ currency-symbol:€", "0\" \"[$€]"),
            ("0\\ [$USD-409]", "currency currency-style", "number decimal-places=0 min-decimal-places=0 min-integer-digits=1 text:~ currency-symbol language=en country=US:USD", "0\" \"[$USD-409]"),
            ("\"€\"0", "float number-style", "text:€ number decimal-places=0 min-decimal-places=0 min-integer-digits=1", null),
            ("[$€-407]General", "float number-style", "text:€ number min-integer-digits=1", "\"€\"General"),
            // Fractions: places a part can have at the most, zeros, what joins it to the whole number.
            ("# ?/?", "float number-style", "fraction min-integer-digits=0 min-numerator-digits=1 max-numerator-digits=1 min-denominator-digits=1 max-denominator-value=9", null),
            ("0\" and \"#?/0?", "float number-style", "fraction min-integer-digits=1 integer-fraction-delimiter=~and~ min-numerator-digits=1 max-numerator-digits=2 min-denominator-digits=2 max-denominator-value=99 zeros-denominator-digits=2", "0\" and \"#?/00"),
            ("#,##0 ??/16", "float number-style", "fraction min-integer-digits=1 grouping=true min-numerator-digits=2 max-numerator-digits=2 denominator-value=16", null),
            // The language's long date, calendars, digits of other scripts.
            ("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "date date-style", "automatic-order=true format-source=language day-of-week style=long text:,~ month style=long textual=true text:~ day text:,~ year style=long", null),
            ("[$-60401]d/m/yyyy", "date date-style", "language=ar country=SA day calendar=hijri text:/ month calendar=hijri text:/ year style=long calendar=hijri", null),
            ("[DBNum1][$-804]General", "float number-style", "language=zh country=CN transliteration-format=一 transliteration-language=zh transliteration-country=CN transliteration-style=long number min-integer-digits=1", null),
            ("[$-D00041E]d", "date date-style", "language=th country=TH transliteration-format=๑ transliteration-language=th transliteration-country=TH transliteration-style=short day", "[$-D00041E]d"),
        })
        {
            var (type, said, again) = Through(code);
            Is(code + " in a file", kind + ": " + style, type + ": " + said);
            Is(code + " read again", read ?? code, again);
        }
        // What LibreOffice says of its own formats, and what its cells show then: blanks by the kind of a sign, as wide as a digit for places without one.
        static byte[] Of(string style, double value) => Book(Row(Number(value, "c")), $"<number:number-style style:name=\"N1\">{style}</number:number-style><style:style style:name=\"c\" style:family=\"table-cell\" style:parent-style-name=\"Default\" style:data-style-name=\"N1\"/>");
        foreach (var (style, value, code, text) in new[]
        {
            ("<number:number number:decimal-places=\"0\" number:min-decimal-places=\"0\" number:min-integer-digits=\"2\" loext:max-blank-integer-digits=\"2\"/><number:text loext:blank-width-char=\"€1\">x€y</number:text>", 5.0, "??\"x€y\"", "\u20075x€y"),
            ("<number:number number:decimal-places=\"0\" number:min-decimal-places=\"0\" number:min-integer-digits=\"2\" loext:max-blank-integer-digits=\"2\"/><number:text loext:blank-width-char=\"€2_-4\">x    y</number:text>", 5.0, "??\"x \"_€_-\"y\"", "\u20075x    y"),
            ("<number:number number:decimal-places=\"0\" number:min-decimal-places=\"0\" number:min-integer-digits=\"3\" loext:max-blank-integer-digits=\"2\"/>", 5.0, "??0", "\u2007\u20075"),
            ("<number:number number:decimal-places=\"2\" number:min-integer-digits=\"1\" number:decimal-replacement=\" \"/>", 5.0, "0.??", "5.\u2007\u2007"),
            ("<number:number number:decimal-places=\"2\" number:min-decimal-places=\"0\" number:min-integer-digits=\"1\" number:decimal-replacement=\"--\"/>", 5.5, "0.00", "5.50"),
            ("<number:scientific-number number:decimal-places=\"1\" number:min-integer-digits=\"1\" number:min-exponent-digits=\"1\" loext:exponent-interval=\"3\" loext:forced-exponent-sign=\"false\"/>", 12345.0, "##0.0E-0", "12.3E3"),
            ("<number:fraction number:min-integer-digits=\"0\" number:min-numerator-digits=\"1\" loext:max-numerator-digits=\"2\" number:min-denominator-digits=\"1\" number:max-denominator-value=\"99\"/>", 0.375, "# #?/#?", " 3/8"),
            ("<number:fraction number:min-integer-digits=\"0\" number:min-numerator-digits=\"2\" number:min-denominator-digits=\"2\" number:max-denominator-value=\"99\"/>", 5.0, "# ??/??", "5 \u2007\u2007 \u2007\u2007"),
        })
        {
            using var book = Workbook.Open(Of(style, value));
            book.Culture = Culture.EnUS;
            Is($"{code} of LibreOffice", (code, text), (book.Sheets[0].Style(0, 0).NumberFormatCode, book.Sheets[0].Text(0, 0)));
        }
        // Excel reads what stands behind the point of a duration as thousandths, "0.5" as five of them (measured with Excel 365).
        foreach (var (seconds, wanted) in new[] { (43200, "PT12H0M0S"), (43200.5, "PT12H0M0.500S"), (129600.05, "PT36H0M0.050S"), (37.1234567, "PT0H0M37.1234567S") })
        {
            using var book = Workbook.Create("S");
            book.Sheets[0]["A1"] = seconds / 86400;
            book.Sheets[0].Format("A1", new FormatChange { NumberFormat = "[h]:mm:ss.000" });
            var file = Saved(book);
            using var again = Workbook.Open(file);
            var told = Part(file, "content.xml").Descendants().Attributes().First(a => a.Name.LocalName == "time-value").Value;
            Is($"{seconds} seconds as a duration", (wanted, Math.Round(seconds, 6)), (told, Math.Round(again.Sheets[0][0, 0].Number * 86400, 6)));
        }
    }

    /// <summary>Ranges with filters and tables: how they were sorted, rows of totals, texts that begin or end with something, columns without empty cells.</summary>
    void Lists()
    {
        // How a file says it: what is let through, and how it was sorted.
        static string Said(byte[] file)
        {
            static string Say(XElement e) => e.Name.LocalName + string.Concat(e.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $" {a.Name.LocalName}={a.Value}")) + (e.HasElements ? $"<{string.Join(' ', e.Elements().Select(Say))}>" : "");
            return string.Join(" | ", Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "database-range").Select(Say));
        }
        // How Excel keeps the sort of a table or of a sheet's filter.
        static string Kept(Workbook book, string part) => string.Join(' ', Part(book.ToArray(WorkbookFormat.OpenXml), part).Descendants().Where(e => e.Name.LocalName is "sortState" or "sortCondition")
            .Select(e => e.Name.LocalName[4..] + string.Concat(e.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $" {a.Name.LocalName}={a.Value}"))));
        static void Fill(Worksheet sheet)
        {
            var rows = new object[] { "Name", "Count", "Jan", 3.0, "Anna", 1.0, "Jo", 2.0 };
            for (var i = 0; i < rows.Length; i++)
                sheet.SetValue(i / 2, i % 2, rows[i] is string text ? text : (double)rows[i]);
        }
        using (var book = Workbook.Create("S"))
        {
            var sheet = book.Sheets[0];
            Fill(sheet);
            var table = sheet.AddTable("A1:B4", "Goods");
            table.Sort(new SortField(1, true));
            table.ShowTotals = true;
            table.AutoFilter(1, ColumnFilter.Matching("=J*"));
            var other = book.AddSheet("Other");
            Fill(other);
            other.AutoFilter("A1:B4");
            other.SortFilter([new SortField(0) { CustomOrder = ["Jo", "Jan"] }, new SortField(1)]);
            other.AutoFilter("A1:B4", 1, ColumnFilter.Matching("<>"));
            var file = Saved(book);
            Is("lists in a file", "database-range name=Goods target-range-address=S.A1:S.B5 display-filter-buttons=true contains-footer=true<filter<filter-condition field-number=0 value=J.* operator=match> sort<sort-by field-number=1 order=descending>>"
                + " | database-range target-range-address=Other.A1:Other.B4 display-filter-buttons=true<filter<filter-condition field-number=0 value= operator=!empty data-type=number> sort<sort-by field-number=0 data-type=Jo,Jan sort-by field-number=1>>", Said(file));
            using var again = Workbook.Open(file);
            var read = again.Tables["Goods"]!;
            Is("a table with totals read again", (1, book.Tables["Goods"]!.Columns[0].TotalsLabel, TotalsFunction.Sum, "=J*"), (read.TotalsRows, read.Columns[0].TotalsLabel, read.Columns[1].TotalsFunction, read.FilterOf(1)?.Criteria1));
            Is("how lists were sorted", "State ref=A2:B4 Condition descending=1 ref=B2:B4 | State ref=A2:B4 Condition ref=A2:A4 customList=Jo,Jan Condition ref=B2:B4", Kept(again, "xl/tables/table1.xml") + " | " + Kept(again, "xl/worksheets/sheet2.xml"));
        }
        // A pattern is a regular expression, the one form Excel writes and reads; where another condition stands beside one LibreOffice takes expressions for texts, so a
        // text becomes one too, and beside anything else its own words stand (measured with both).
        foreach (var (first, second, said) in new (string, string?, string)[]
        {
            ("=*a?n*", null, ".*a.n.* match"), ("<>*(x)+", null, @".*\(x\)\+ !match"), ("=a~?*", null, @"a\?.* match"), ("=J*", "=A.b", @"J.* match A\.b match"), ("<>*n", ">K", "n does-not-end-with K >"),
            ("=J*", "<>3", "J begins-with 3 !="), ("=*~**", ">=K", "* contains K >="), ("=J?n*", "<K", "J.n.* match K <"),
        })
        {
            using var book = Workbook.Create("S");
            Fill(book.Sheets[0]);
            book.Sheets[0].AutoFilter("A1:B4", 1, ColumnFilter.Matching(first, second));
            var file = Saved(book);
            Is($"a filter by {first} and {second}", said, string.Join(' ', Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "filter-condition").Select(e => $"{Of(e, "value")} {Of(e, "operator")}")));
            using var again = Workbook.Open(file);
            Is($"a filter by {first} and {second} read again", (first, second), (again.Sheets[0].FilterOf(1)?.Criteria1, again.Sheets[0].FilterOf(1)?.Criteria2));
        }
        foreach (var (expression, whole, criteria) in new (string, string, string?)[] { ("^J.*n$", "true", "=J*n"), ("J", "false", "=*J*"), ("^J", "false", "=J*"), (@"\*.+", "true", "=~*?*"), ("[JK].*", "true", null), (@"\w.*", "true", null) })
        {
            using var book = Workbook.Open(Book(Row(Cell("Name")) + Row(Cell("Jan")) + Row(Cell("Anna")), before: $"<table:calculation-settings table:search-criteria-must-apply-to-whole-cell=\"{whole}\"/>",
                after: "<table:database-ranges><table:database-range table:name=\"__Anonymous_Sheet_DB__0\" table:target-range-address=\"S.A1:S.A3\" table:display-filter-buttons=\"true\"><table:filter><table:filter-condition table:field-number=\"0\" "
                    + $"table:value=\"{expression}\" table:operator=\"match\"/></table:filter></table:database-range></table:database-ranges>"));
            Is($"a filter by the expression {expression}, {(whole == "true" ? "for the whole cell" : "for a part of it")}", criteria, book.Sheets[0].FilterOf(1)?.Criteria1);
        }
        // LibreOffice's words, and a sort changed in place: what the program adds to a range stays, what is reckoned for groups stands behind.
        var ranges = "<table:database-ranges>"
            + "<table:database-range table:name=\"Goods\" table:target-range-address=\"S.A1:S.B5\" calcext:contains-footer=\"true\" table:display-filter-buttons=\"true\"><table:filter><table:filter-condition table:field-number=\"0\" table:value=\"n\" table:operator=\"does-not-end-with\"/></table:filter>"
            + "<table:sort table:language=\"en\"><table:sort-by table:field-number=\"0\" table:data-type=\"automatic\"/><table:sort-by table:field-number=\"0\" table:data-type=\"automatic\"/></table:sort><table:subtotal-rules/></table:database-range>"
            + "<table:database-range table:name=\"__Anonymous_Sheet_DB__0\" table:target-range-address=\"S.D1:S.D3\" table:display-filter-buttons=\"true\"><table:filter><table:filter-and><table:filter-condition table:field-number=\"0\" table:value=\"J\" table:operator=\"begins-with\"/>"
            + "<table:filter-condition table:field-number=\"0\" table:value=\"k\" table:operator=\"does-not-contain\"/></table:filter-and></table:filter></table:database-range></table:database-ranges>";
        var rows = Row(Cell("Name"), Cell("Count"), Cell(""), Cell("List")) + Row(Cell("Anna"), Number(1), Cell(""), Cell("Jan")) + Row(Cell("Jan"), Number(3), Cell(""), Cell("Jack")) + Row(Cell("Jo"), Number(2)) + Row(Cell("Sum"), Number(6, null, "=SUBTOTAL(9;[.B2:.B4])"));
        using (var book = Workbook.Open(Book(rows, after: ranges)))
        {
            var (sheet, table) = (book.Sheets[0], book.Tables["Goods"]!);
            Is("a table of LibreOffice", (1, "Sum", TotalsFunction.Custom, "SUBTOTAL(9,B2:B4)", "<>*n"), (table.TotalsRows, table.Columns[0].TotalsLabel, table.Columns[1].TotalsFunction, table.Columns[1].TotalsFormula, table.FilterOf(1)?.Criteria1));
            Is("a filter of LibreOffice", ("=J*", "<>*k*"), (sheet.FilterOf(1)?.Criteria1, sheet.FilterOf(1)?.Criteria2));
            Is("a table of LibreOffice, how it was sorted", "State ref=A2:B4 Condition ref=A2:A4", Kept(book, "xl/tables/table1.xml"));
            table.Sort(new SortField(1, true));
            Is("a table sorted in place", "database-range name=Goods target-range-address=S.A1:S.B5 contains-footer=true display-filter-buttons=true<filter<filter-condition field-number=0 value=n operator=does-not-end-with> sort<sort-by field-number=1 order=descending> subtotal-rules>",
                Said(Saved(book)).Split(" | ")[0]);
        }
    }

    /// <summary>Pages: a paper nobody chose is not said, and the first page's number is.</summary>
    void Pages()
    {
        static string Told(byte[] file) => string.Join("; ", Part(file, "styles.xml").Descendants().Where(e => e.Name.LocalName == "page-layout").Select(l => l.Elements().First())
            .Select(p => $"{Of(p, "page-width") ?? "-"} {Of(p, "page-height") ?? "-"} {Of(p, "print-orientation") ?? "-"} {Of(p, "first-page-number") ?? "-"}")) + " " + string.Join(',', Part(file, "styles.xml").Descendants().Where(e => e.Name.LocalName == "master-page").Select(m => Of(m, "display-name") ?? "-"));
        using var book = Workbook.Create("A sheet");
        var sheet = book.Sheets[0];
        sheet["A1"] = 1;
        Is("a page nobody chose", "- - portrait continue PageStyle_A sheet", Told(Saved(book)));
        sheet.PageSetup = sheet.PageSetup with { PaperSize = 9, FirstPageNumber = 3 };
        Is("a page of A4", "210mm 297mm portrait 3 PageStyle_A sheet", Told(Saved(book)));
        using var again = Workbook.Open(Saved(book));
        Is("the page read again", "9 3", $"{again.Sheets[0].PageSetup.PaperSize} {again.Sheets[0].PageSetup.FirstPageNumber}");
        // A sheet that says how it prints and leaves the paper out means Letter, unless the printer's own settings are not to count; one that says nothing prints on the user's (measured with Excel).
        sheet.PageSetup = sheet.PageSetup with { PaperSize = 5, Orientation = PageOrientation.Landscape };
        var legal = book.ToArray(WorkbookFormat.OpenXml);
        foreach (var (what, from, to, wanted) in new[] { ("a paper named", " paperSize=\"5\"", " paperSize=\"5\"", "5 1008x612"), ("a paper left out", " paperSize=\"5\"", "", "1 792x612"),
            ("the printer's own", " paperSize=\"5\"", " paperSize=\"0\"", "0 842x595"), ("no settings of a printer", " paperSize=\"5\"", " usePrinterDefaults=\"0\"", "0 842x595") })
        {
            using var made = Workbook.Open(Changed(legal, "xl/worksheets/sheet1.xml", (from, to)));
            Is(what, wanted, $"{made.Sheets[0].PageSetup.PaperSize} {made.Pages()[0].Width:0}x{made.Pages()[0].Height:0}");
            made.Sheets[0].PageSetup = made.Sheets[0].PageSetup with { Scale = 90 };
            using var kept = Workbook.Open(made.ToArray(WorkbookFormat.OpenXml));
            Is(what + ", another setting changed", wanted, $"{kept.Sheets[0].PageSetup.PaperSize} {kept.Pages()[0].Width:0}x{kept.Pages()[0].Height:0}");
        }
        sheet.PageSetup = sheet.PageSetup with { PaperSize = 0 };
        using (var made = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)))
            Is("the user's own paper again", "0 842x595", $"{made.Sheets[0].PageSetup.PaperSize} {made.Pages()[0].Width:0}x{made.Pages()[0].Height:0}");
        // Files of LibreOffice, changed in place: a new sheet's page has no paper. LibreOffice prints notes that show, whatever a page says.
        static string Set(Worksheet sheet) => $"{sheet.PageSetup.PaperSize} {sheet.PageSetup.Scale} {sheet.PageSetup.Notes}";
        var file = Book(Row(Cell("a")));
        using (var other = Workbook.Open(file))
        {
            other.AddSheet("New");
            using var read = Workbook.Open(Saved(other));
            Is("the page of a new sheet in place", "0 100 AsDisplayed", Set(read.Sheets[1]));
            Is("no word of notes for it", "", string.Join(' ', Part(Saved(other), "styles.xml").Descendants().Select(e => Of(e, "print")).Where(p => p != null && p.Contains("annotations", StringComparison.Ordinal))));
        }
        using (var other = Workbook.Open(file))
        {
            other.Sheets[0].PageSetup = other.Sheets[0].PageSetup with { Scale = 80 };
            using var read = Workbook.Open(Saved(other));
            Is("a page changed in a file without one", "0 80 AsDisplayed", Set(read.Sheets[0]));
        }
    }
}
