using System.Globalization;
using System.Text;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// A workbook as an OpenDocument spreadsheet (ODF 1.3), written so that Excel and LibreOffice both take the most of it.
/// Where the two differ, the file says a thing twice, each time in the words one of them reads and the other passes
/// over: conditions as maps of the cells' styles for Excel and as LibreOffice's own conditional formats (with the color
/// scales, bars and icons Excel's files leave out), areas to print as names and as attributes of the tables.
/// </summary>
sealed partial class OdsWriter
{
    const string Version = "1.3";

    readonly Workbook book;
    readonly Culture culture;
    readonly OdsStyleWriter styles;
    readonly Markup body = Markup.Piece();

    /// <summary>What is written where that is to be held against another writing, and of what of its file the workbook was made; null for a file.</summary>
    readonly OdsTold? told;
    readonly OdsMarks? marks;

    OdsWriter(Workbook book, bool template, OdsMarks? marks = null)
    {
        (this.book, culture, this.marks) = (book, book.Culture, marks);
        told = marks != null ? new OdsTold() : null;
        styles = new OdsStyleWriter(book, told != null);
        output = new OdfOutput(MediaType + (template ? "-template" : ""), prefix: "D") { Marking = told != null };
    }

    /// <summary>What a workbook that was read from a file of OpenDocument comes to, to be held against what it came to before.</summary>
    public static OdsTold Tell(Workbook book, OdsMarks marks)
    {
        foreach (var sheet in book.Sheets)
            sheet.Load();
        var writer = new OdsWriter(book, false, marks);
        writer.told!.Package = writer.Package(null);
        return writer.told;
    }

    /// <exception cref="InvalidOperationException">A sheet is protected with a password; Excel refuses such a workbook, too.</exception>
    /// <param name="password">What the file is encrypted with, as LibreOffice does it; Excel opens no such file.</param>
    public static byte[] Write(Workbook book, string? password = null, bool template = false)
    {
        Allow(book);
        return new OdsWriter(book, template).Package(password);
    }

    /// <summary>What keeps the history of changes from being ended where no password is asked for: the key made of an empty one.</summary>
    static readonly string NoPassword = Convert.ToBase64String(System.Security.Cryptography.SHA1.HashData([]));

    /// <summary>Refuses a workbook the format cannot carry over.</summary>
    /// <exception cref="InvalidOperationException">A sheet or the history of changes is protected with a password.</exception>
    public static void Allow(Workbook book)
    {
        if (book.SharingAsksPassword)
            throw new InvalidOperationException("The history of changes is protected with a password, which an OpenDocument file cannot carry over. Take the protection away first.");
        foreach (var sheet in book.Sheets)
        {
            sheet.Load();
            if (Refusals.ProtectionOf(sheet) is { } protection && Passwords.Has(protection, ""))
                throw new InvalidOperationException($"The sheet {sheet.Name} is protected with a password, which an OpenDocument file cannot carry over. Take the protection away first.");
        }
    }

    /// <summary>A color as #RRGGBB.</summary>
    public static string Hex(uint rgb) => "#" + (rgb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

    /// <summary>A length in points.</summary>
    public static string Points(double points) => points.ToString("0.####", CultureInfo.InvariantCulture) + "pt";

    byte[] Package(string? password)
    {
        Spreadsheet();
        if (told != null)
        {
            foreach (var (name, format) in marks!.Formats)
                told.Styles[name] = styles.Cell(format).Name;
        }
        styles.Name(output.Faces.Select(f => (string?)f.Attribute(OdfNs.Style + "name") ?? ""));
        var content = new Markup();
        Document(content, "office:document-content");
        styles.Fonts(content);
        content.Start("office:automatic-styles");
        styles.Automatic(content);
        foreach (var style in output.Pages.Made)
            content.Raw(Bare(style));
        content.End().Start("office:body").Raw(body.Written);

        var looks = new Markup();
        Document(looks, "office:document-styles");
        styles.Fonts(looks);
        looks.Start("office:styles");
        foreach (var definition in output.Definitions.Concat(output.Common))
            looks.Raw(Bare(definition));
        styles.Common(looks);
        looks.End().Start("office:automatic-styles").Raw(layouts.Written).Raw(pageTexts.Written).End().Start("office:master-styles").Raw(masters.Written).End();

        output.Package.Add("content.xml", Xml, content.ToArray());
        output.Package.Add("styles.xml", Xml, looks.ToArray());
        output.Package.Add("meta.xml", Xml, Meta());
        output.Package.Add("settings.xml", Xml, Settings());
        return output.Package.ToArray(password);
    }

    const string Xml = "text/xml";
    const string MediaType = "application/vnd.oasis.opendocument.spreadsheet";

    void Document(Markup output, string root)
    {
        output.Start(root);
        foreach (var (prefix, uri) in OdfNs.Usual)
            output.Attr("xmlns:" + prefix, uri.NamespaceName);
        output.Attr("xmlns:fs", told != null ? Docx.Wml.Own.NamespaceName : null).Attr("office:version", Version);
    }

    // ---------------------------------------------------------------- the spreadsheet

    /// <summary>The sheets the file has as tables: those with cells, and those of a chart alone.</summary>
    void Spreadsheet()
    {
        body.Start("office:spreadsheet");
        if (book.IsProtected)
            body.Attr("table:structure-protected", "true");
        Changes();
        body.Start("table:calculation-settings").Attr("table:case-sensitive", "false").Attr("table:search-criteria-must-apply-to-whole-cell", "true").Attr("table:use-wildcards", "true")
            .Attr("table:use-regular-expressions", "false").Attr("table:automatic-find-labels", "false");
        if (book.Date1904)
            body.Start("table:null-date").Attr("table:value-type", "date").Attr("table:date-value", "1904-01-01").End();
        if (book.Iterate)
            body.Start("table:iteration").Attr("table:status", "enable").Attr("table:steps", book.MaxIterations).Attr("table:maximum-difference", book.MaxChange).End();
        body.End();
        Validations();
        foreach (var sheet in book.Sheets)
            Table(sheet);
        Names(null);
        DatabaseRanges();
        Pivots();
        Consolidation();
        body.End();
    }

    /// <summary>The defined names of the workbook or of one sheet: cells as ranges, all others as expressions.</summary>
    void Names(Worksheet? sheet)
    {
        if ((sheet ?? book.Sheets.FirstOrDefault()) is not { } home)
            return;
        var at = OdsFormulaWriter.Address(home, new RangeRef(0, 0, 0, 0), absolute: true);
        var begun = false;
        foreach (var name in book.Names)
        {
            if (name.Sheet != sheet || name.Name.EndsWith("_FilterDatabase", StringComparison.OrdinalIgnoreCase))
                continue;
            if (name.Parts is not { } parts || OdsFormulaWriter.Write(book, home, parts, 0, 0, named: true) is not { Length: > 0 } formula)
                continue;
            if (!begun)
                body.Start("table:named-expressions");
            begun = true;
            var shown = name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ? name.Name[6..] : name.Name;
            if (Cells(name.Parts, home) is { } cells)
                body.Start("table:named-range").Attr("table:name", shown).Attr("table:cell-range-address", cells);
            else
                body.Start("table:named-expression").Attr("table:name", shown).Attr("table:expression", "of:=" + formula);
            body.Attr("table:base-cell-address", at).End();
        }
        if (begun)
            body.End();
    }

    /// <summary>The cells a formula names and nothing more, with absolute references, as an address; null for any other.</summary>
    static string? Cells(Formulas.ParsedFormula formula, Worksheet home)
    {
        if (formula.Root is not Formulas.RefNode { Kind: Formulas.RefKind.Cell or Formulas.RefKind.Area, RowAbsolute1: true, ColumnAbsolute1: true } reference
            || reference.Kind == Formulas.RefKind.Area && !(reference.RowAbsolute2 && reference.ColumnAbsolute2) || reference.Sheet is { Book: not (null or "0") } or { Last: not null })
            return null;
        var sheet = reference.Sheet?.First is { } first ? home.Workbook.Sheets.FirstOrDefault(s => s.Name.Equals(first, StringComparison.OrdinalIgnoreCase)) : home;
        return sheet == null ? null : OdsFormulaWriter.Address(sheet, reference.Resolve(0, 0), absolute: true);
    }

    // ---------------------------------------------------------------- what the file says of itself

    byte[] Meta()
    {
        var output = new Markup();
        output.Start("office:document-meta").Attr("xmlns:office", OdsNs.Office).Attr("xmlns:meta", OdsNs.Meta).Attr("xmlns:dc", OdsNs.Dc).Attr("office:version", Version).Start("office:meta");
        var properties = book.Properties;
        void Say(string element, string? text)
        {
            if (!string.IsNullOrEmpty(text))
                output.Start(element).Text(Clean(text)).End();
        }
        Say("meta:generator", "FreeSlate");
        Say("dc:title", properties.Title);
        Say("dc:subject", properties.Subject);
        Say("dc:description", properties.Comments);
        foreach (var word in (properties.Keywords ?? "").Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            Say("meta:keyword", word);
        var people = !book.RemovesPersonalInformation;
        Say("meta:initial-creator", people ? properties.Author : null);
        Say("dc:creator", people ? properties.Author : null);
        Say("meta:creation-date", properties.Created?.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture));
        void Own(string name, string? text, string type = "string")
        {
            if (!string.IsNullOrEmpty(text))
                output.Start("meta:user-defined").Attr("meta:name", name).Attr("meta:value-type", type).Text(Clean(text)).End();
        }
        Own("Category", properties.Category);
        Own("Company", people ? properties.Company : null);
        Own("Manager", people ? properties.Manager : null);
        foreach (var (name, value) in book.CustomProperties)
        {
            switch (value)
            {
                case DateTime date:
                    Own(name, date.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture), "date");
                    break;
                case bool flag:
                    Own(name, flag ? "true" : "false", "boolean");
                    break;
                case IFormattable number:
                    Own(name, number.ToString(null, CultureInfo.InvariantCulture), "float");
                    break;
                default:
                    Own(name, value?.ToString());
                    break;
            }
        }
        return output.ToArray();
    }

    /// <summary>How the window shows the sheets, in the items LibreOffice has for it.</summary>
    byte[] Settings()
    {
        var output = new Markup();
        output.Start("office:document-settings").Attr("xmlns:office", OdsNs.Office).Attr("xmlns:config", OdsNs.Config).Attr("xmlns:ooo", "http://openoffice.org/2004/office").Attr("office:version", Version).Start("office:settings")
            .Start("config:config-item-set").Attr("config:name", "ooo:view-settings").Start("config:config-item-map-indexed").Attr("config:name", "Views").Start("config:config-item-map-entry");
        void Item(string name, string type, string value) => output.Start("config:config-item").Attr("config:name", name).Attr("config:type", type).Text(value).End();
        void Whole(string name, int value, string type = "int") => Item(name, type, value.ToString(CultureInfo.InvariantCulture));
        void Flag(string name, bool value) => Item(name, "boolean", value ? "true" : "false");
        Item("ViewId", "string", "view1");
        var front = book.Sheets.Count > 0 ? book.ActiveSheet : null;
        var shown = front?.View ?? new SheetView();
        output.Start("config:config-item-map-named").Attr("config:name", "Tables");
        foreach (var sheet in book.Sheets.Where(s => s.Kind is SheetKind.Worksheet or SheetKind.Macro))
        {
            var view = sheet.View;
            var (down, across) = (sheet.FrozenRows, sheet.FrozenColumns);
            var split = sheet.SplitPixels;
            var active = sheet.ActiveCell;
            output.Start("config:config-item-map-entry").Attr("config:name", sheet.Name);
            Whole("CursorPositionX", active.Column);
            Whole("CursorPositionY", active.Row);
            var (left, top) = (view.TopLeft.Column, view.TopLeft.Row);
            var scrolled = sheet.ScrolledCell;
            Whole("HorizontalSplitMode", across > 0 ? 2 : split.Across > 0 ? 1 : 0, "short");
            Whole("VerticalSplitMode", down > 0 ? 2 : split.Down > 0 ? 1 : 0, "short");
            Whole("HorizontalSplitPosition", across > 0 ? left + across : (int)Math.Round(split.Across));
            Whole("VerticalSplitPosition", down > 0 ? top + down : (int)Math.Round(split.Down));
            var (divided, over) = (across > 0 || split.Across > 0, down > 0 || split.Down > 0);
            Whole("ActiveSplitRange", divided && over ? 3 : divided ? 1 : 2, "short");
            Whole("PositionLeft", left);
            Whole("PositionRight", divided ? scrolled.Column : 0);
            Whole("PositionTop", over ? top : 0);
            Whole("PositionBottom", over ? scrolled.Row : top);
            Whole("ZoomType", 0, "short");
            Whole("ZoomValue", view.Zoom);
            Whole("PageViewZoomValue", 60);
            Flag("ShowGrid", view.GridLines);
            // LibreOffice hides zeros in all tables or in none; this engine reads it of each.
            if (view.Zeros != shown.Zeros)
                Flag("ShowZeroValues", view.Zeros);
            output.End();
        }
        output.End();
        // A damaged workbook may have no sheet at all.
        if (front != null)
            Item("ActiveTable", "string", front.Name);
        Whole("ZoomType", 0, "short");
        Whole("ZoomValue", shown.Zoom);
        Flag("ShowGrid", shown.GridLines);
        Flag("ShowZeroValues", shown.Zeros);
        Flag("HasColumnRowHeaders", shown.Headings);
        Flag("IsOutlineSymbolsSet", shown.OutlineSymbols);
        if (book.IsSharingProtected)
        {
            output.End().End().End().Start("config:config-item-set").Attr("config:name", "ooo:configuration-settings");
            Item("TrackedChangesProtectionKey", "base64Binary", NoPassword);
        }
        return output.ToArray();
    }

    /// <summary>A text without the characters markup cannot carry.</summary>
    static string Clean(string text)
    {
        var bad = false;
        foreach (var c in text)
            bad |= c < 0x20 && c is not ('\t' or '\n' or '\r') || c is '\uFFFE' or '\uFFFF';
        if (!bad)
            return text;
        var clean = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (!(c < 0x20 && c is not ('\t' or '\n' or '\r') || c is '\uFFFE' or '\uFFFF'))
                clean.Append(c);
        }
        return clean.ToString();
    }

    /// <summary>A text as the content of a paragraph: a blank more than one in a row, at the start or the end as text:s, tabs as text:tab.</summary>
    static void Characters(Markup output, string text, bool start = true, bool end = true)
    {
        text = Clean(text);
        var from = 0;
        for (var i = 0; i < text.Length;)
        {
            if (text[i] is not (' ' or '\t' or '\r' or '\n'))
            {
                i++;
                continue;
            }
            if (text[i] != ' ')
            {
                if (i > from)
                    output.Text(text[from..i]);
                output.Start(text[i] == '\t' ? "text:tab" : "text:line-break").End();
                from = ++i;
                continue;
            }
            var run = i;
            while (run < text.Length && text[run] == ' ')
                run++;
            // One blank between two characters is itself.
            var plain = !(i == 0 && start) && !(run == text.Length && end) && !(i > 0 && text[i - 1] is '\t' or '\n') ? 1 : 0;
            if (run - i == plain)
            {
                i = run;
                continue;
            }
            if (i + plain > from)
                output.Text(text[from..(i + plain)]);
            output.Start("text:s");
            if (run - i - plain > 1)
                output.Attr("text:c", run - i - plain);
            output.End();
            from = i = run;
        }
        if (from < text.Length)
            output.Text(from == 0 ? text : text[from..]);
    }
}
