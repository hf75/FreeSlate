using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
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
        output = new OdfOutput(MediaType + (template ? "-template" : ""), prefix: "D", telling: told != null) { Marking = told != null };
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

    /// <exception cref="InvalidOperationException">A sheet is protected with a password of which only the hash is known that Excel writes since 2013; Excel refuses any with a password.</exception>
    /// <param name="password">What the file is encrypted with, as LibreOffice does it; Excel opens no such file.</param>
    public static byte[] Write(Workbook book, string? password = null, bool template = false)
    {
        Allow(book);
        return new OdsWriter(book, template).Package(password);
    }

    /// <summary>What keeps the history of changes from being ended where no password is asked for: the key made of an empty one.</summary>
    static readonly string NoPassword = Convert.ToBase64String(System.Security.Cryptography.SHA1.HashData([]));

    /// <summary>Refuses a workbook the format cannot carry over.</summary>
    /// <exception cref="InvalidOperationException">A sheet or the history of changes is protected with a password that a file cannot say.</exception>
    public static void Allow(Workbook book)
    {
        if (book.SharingAsksPassword)
            throw new InvalidOperationException("The history of changes is protected with a password, which an OpenDocument file cannot carry over. Take the protection away first.");
        foreach (var sheet in book.Sheets)
        {
            sheet.Load();
            if (sheet.AsksPassword && Key(sheet) == null)
                throw new InvalidOperationException($"The sheet {sheet.Name} is protected with a password of which only Excel's hash is known, and an OpenDocument file cannot carry that over. Take the protection away first, or protect the sheet anew.");
        }
    }

    /// <summary>What a file says of the password of a sheet's protection: what is known of it, or what LibreOffice makes of Excel's short hash. Null for none.</summary>
    static OdsKey? Key(Worksheet sheet) => Refusals.ProtectionOf(sheet) is not { } protection ? null
        : sheet.Key ?? (protection.Attribute("hashValue") == null && Passwords.Short(protection, "") is > 0 and var hash ? OdsKey.Of(hash) : null);

    void Said(OdsKey? key)
    {
        if (key != null)
            body.Attr("table:protection-key", key.Value).Attr("table:protection-key-digest-algorithm", key.Algorithm).Attr("loext:protection-key-digest-algorithm-2", key.Behind);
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
            // Cells that name no style have this one, also where the file says nothing of it.
            told.Styles.TryAdd("Default", styles.Cell(0).Name);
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
        output.Package.Add("meta.xml", Meta());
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
        // Excel does not open a file that has a password for its structure: it is only told where a file that says one is changed in place.
        if (book.IsProtected && told != null)
            Said(book.Key);
        Changes();
        body.Start("table:calculation-settings").Attr("table:case-sensitive", "false").Attr("table:search-criteria-must-apply-to-whole-cell", "true").Attr("table:use-wildcards", "true")
            .Attr("table:use-regular-expressions", "false").Attr("table:automatic-find-labels", "false").Attr("table:precision-as-shown", book.PrecisionAsDisplayed ? "true" : null);
        if (book.Date1904)
            body.Start("table:null-date").Attr("table:value-type", "date").Attr("table:date-value", "1904-01-01").End();
        // The numbers of an iteration that is switched off are kept for when it is switched on.
        if (book.Iterate || book.MaxIterations != 100 || book.MaxChange != 0.001)
            body.Start("table:iteration").Attr("table:status", book.Iterate ? "enable" : null).Attr("table:steps", book.MaxIterations).Attr("table:maximum-difference", book.MaxChange).End();
        body.End();
        Validations();
        foreach (var sheet in book.Sheets)
            Table(sheet);
        Files();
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
        var begun = false;
        foreach (var name in book.Names)
        {
            if (name.Sheet != sheet || name.Name.EndsWith("_FilterDatabase", StringComparison.OrdinalIgnoreCase))
                continue;
            if (name.Parts is not { } parts || OfData(name) != null)
                continue;
            var from = OdsFormulaWriter.Origin(parts);
            if (OdsFormulaWriter.Write(book, home, parts, from.Row, from.Column, named: true) is not { Length: > 0 } formula)
                continue;
            if (!begun)
                body.Start("table:named-expressions");
            begun = true;
            var shown = name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ? name.Name[6..] : name.Name;
            // A name that is not listed is an expression whatever it stands for: the word LibreOffice has for hidden ranges is none of the standard's (measured), that for expressions is of a space of its own.
            if (!name.Hidden && Cells(name.Parts, home) is { } cells)
                body.Start("table:named-range").Attr("table:name", shown).Attr("table:cell-range-address", cells);
            else
                body.Start("table:named-expression").Attr("table:name", shown).Attr("table:expression", "of:=" + formula).Attr("loext:hidden", name.Hidden ? "true" : null);
            body.Attr("table:base-cell-address", OdsFormulaWriter.Address(home, new RangeRef(from), absolute: true)).End();
        }
        if (begun)
            body.End();
    }

    /// <summary>The cells a formula names and nothing more, with absolute references, as an address; null for any other.</summary>
    static string? Cells(Formulas.ParsedFormula formula, Worksheet home) => Spanning(formula, home) is var (sheet, range) ? OdsFormulaWriter.Address(sheet, range, absolute: true) : null;

    static (Worksheet Sheet, RangeRef Range)? Spanning(Formulas.ParsedFormula formula, Worksheet home)
    {
        if (formula.Root is not Formulas.RefNode { Kind: Formulas.RefKind.Cell or Formulas.RefKind.Area, RowAbsolute1: true, ColumnAbsolute1: true } reference
            || reference.Kind == Formulas.RefKind.Area && !(reference.RowAbsolute2 && reference.ColumnAbsolute2) || reference.Sheet is { Book: not (null or "0") } or { Last: not null })
            return null;
        // One that names no sheet means that on which the name is used, which is no range of its own.
        var sheet = reference.Sheet?.First is { } first ? home.Workbook.Sheets.FirstOrDefault(s => s.Name.Equals(first, StringComparison.OrdinalIgnoreCase)) : null;
        return sheet == null ? null : (sheet, reference.Resolve(0, 0));
    }

    /// <summary>The cells of a name the file has as a range of data, which is told as one where that file is changed in place; null for any other.</summary>
    (Worksheet Sheet, RangeRef Range)? OfData(DefinedName name) => told != null && name is { OfData: true, Hidden: false, Parts: { } parts } && book.Sheets.Count > 0 ? Spanning(parts, book.Sheets[0]) : null;

    // ---------------------------------------------------------------- what the file says of itself

    XElement Meta()
    {
        // A part that cannot be read says nothing.
        XDocument Load(string part)
        {
            try
            {
                using var stream = new MemoryStream(book.Package.ReadBytes(part), false);
                return XDocument.Load(stream);
            }
            catch (XmlException)
            {
                return new XDocument();
            }
        }
        return OdfOutput.Root("document-meta", OdfMeta.Write(book.Package, Load, !book.RemovesPersonalInformation));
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
        output.End().End().End().Start("config:config-item-set").Attr("config:name", "ooo:configuration-settings");
        // LibreOffice's ADDRESS and INDIRECT speak of cells as Excel's do by this (measured: 'My sheet'!$B$1 instead of 'My sheet'.$B$1). A file that is changed in place keeps its own word.
        if (told == null)
            Whole("SyntaxStringRef", 2, "short");
        if (book.CalculationMode == CalculationMode.Manual)
            Flag("AutoCalculate", false);
        if (book.ReadOnlyRecommended)
            Flag("LoadReadonly", true);
        if (book.IsSharingProtected)
            Item("TrackedChangesProtectionKey", "base64Binary", NoPassword);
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

    /// <summary>
    /// A text as the content of a paragraph: a blank more than one in a row, at the start or the end as text:s, tabs as text:tab. Of a link in a cell LibreOffice leaves such elements out and
    /// takes the characters as they stand, while others make one blank of several (measured): there all the blanks stand, and those the others miss are said behind them.
    /// </summary>
    /// <param name="output">Where to write.</param>
    /// <param name="text">The text, or a piece of it.</param>
    /// <param name="start">Whether blanks at its start would fall away.</param>
    /// <param name="end">Whether blanks at its end would fall away.</param>
    /// <param name="linked">Whether the text stands in the link of a cell.</param>
    /// <returns>Whether blanks that follow a linked text would fall away, since it ends with one that stands as it is.</returns>
    static bool Characters(Markup output, string text, bool start = true, bool end = true, bool linked = false)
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
                if (linked && text[i] == '\t')
                {
                    i++;
                    continue;
                }
                if (i > from)
                    output.Text(text[from..i]);
                output.Start(text[i] == '\t' ? "text:tab" : "text:line-break").End();
                from = ++i;
                continue;
            }
            var run = i;
            while (run < text.Length && text[run] == ' ')
                run++;
            if (linked)
            {
                var (leading, trailing) = (i == 0 && start, run == text.Length && end);
                // A single blank at the end would be two for the others, if it stood before the one that is said.
                var stand = run - i == 1 && trailing && !leading ? i : run;
                var missing = run - i - (leading || stand == i ? 0 : 1);
                if (missing > 0)
                {
                    if (stand > from)
                        output.Text(text[from..stand]);
                    output.Start("text:s");
                    if (missing > 1)
                        output.Attr("text:c", missing);
                    output.End();
                    from = run;
                }
                i = run;
                continue;
            }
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
        return from < text.Length && text[^1] == ' ';
    }
}
