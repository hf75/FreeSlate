using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Writes a workbook read from a BIFF file as the package Excel writes when it saves such a workbook as .xlsx: the
/// workbook part with the sheets, names and settings, the styles, the shared strings, each sheet with its cells,
/// formulas, rows, columns, merged cells, hyperlinks, conditional formats, validations, window and printing, the notes
/// with their drawings, the external workbooks the formulas name, the theme.
/// </summary>
sealed partial class XlsxParts
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    readonly XlsBook book;
    readonly BookFonts fonts;

    /// <summary>The fonts its columns and texts are measured in.</summary>
    internal BookFonts Fonts => fonts;

    readonly XlsxStyles styles;
    readonly FormulaDecoder decoder;
    readonly ZipArchive zip;
    readonly StringBuilder types = new();
    readonly StringBuilder bookRelationships = new();
    int relationship;

    /// <summary>The shared strings: those of the SST record, then the texts cells hold themselves (LABEL records).</summary>
    readonly List<XlsString> strings;
    readonly Dictionary<string, int> labels = new(StringComparer.Ordinal);


    /// <summary>The number of each external workbook (SUPBOOK) among the package's external links, from one.</summary>
    readonly Dictionary<int, int> externalNumbers = [];

    /// <summary>
    /// The place of each sheet among the tabs of the workbook written, -1 for the modules of Excel 5.0 and 95: these kept
    /// their programs on sheets of their own, which count among the numbers of sheets and which later versions do not show
    /// (after the documentation: no file with modules was at hand to measure).
    /// </summary>
    readonly int[] tabs;

    XlsxParts(XlsBook book, BookFonts fonts, ZipArchive zip)
    {
        (this.book, this.fonts, this.zip) = (book, fonts, zip);
        themePart = ThemeOf(book);
        styles = new XlsxStyles(book, fonts, ThemeFonts(themePart));

        strings = [.. book.Strings];
        var number = 0;
        for (var i = 0; i < book.SupBooks.Count; i++)
        {
            if (book.SupBooks[i].Kind == 0)
                externalNumbers[i] = ++number;
        }
        decoder = new FormulaDecoder(book, i => externalNumbers.TryGetValue(i, out var n) ? n : 0);

        tabs = new int[book.Sheets.Count];
        var modules = book.Sheets.All(s => s.Type == ModuleType);
        for (var (i, tab) = (0, 0); i < tabs.Length; i++)
            tabs[i] = modules || book.Sheets[i].Type != ModuleType ? tab++ : -1;
    }

    const int ModuleType = 6;

    /// <summary>The number of the sheet a window shows: the one the file names, or the next one that is not hidden (measured).</summary>
    int Active(XlsWindow window)
    {
        var active = window.ActiveSheet >= 0 && window.ActiveSheet < book.Sheets.Count ? window.ActiveSheet : 0;
        for (var i = 0; i < book.Sheets.Count; i++)
        {
            var next = (active + i) % book.Sheets.Count;
            if (book.Sheets[next].State == 0 && tabs[next] >= 0)
                return next;
        }
        return tabs.Length > 0 && tabs[active] < 0 ? Array.FindIndex(tabs, t => t >= 0) : active;
    }

    static string A1(int row, int column) => new CellRef(row, column).ToString();

    /// <summary>The package of a workbook read from a BIFF file, as the bytes of a zip archive.</summary>
    /// <param name="book">The workbook read.</param>
    /// <param name="fonts">The fonts its columns and texts are measured in; the computer's where null.</param>
    public static byte[] Write(XlsBook book, BookFonts? fonts = null)
    {
        using var buffer = new MemoryStream();
        XlsxParts parts;
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            parts = new XlsxParts(book, fonts ?? BookFonts.Default, zip);
            parts.Write();
        }
        return LaterParts.Add(book, parts, buffer.ToArray());
    }

    void Entry(string name, byte[] content)
    {
        using var stream = zip.CreateEntry(name, CompressionLevel.Fastest).Open();
        stream.Write(content);
    }

    void Entry(string name, string content) => Entry(name, Encoding.UTF8.GetBytes(content));

    string BookRelationship(string type, string target, string kinds = OfficeRelationships)
    {
        var id = "rId" + ++relationship;
        bookRelationships.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(kinds).Append('/')
            .Append(type).Append("\" Target=\"").Append(target).Append("\"/>");
        return id;
    }

    void Override(string part, string type) =>
        types.Append("<Override PartName=\"").Append(part).Append("\" ContentType=\"").Append(type).Append("\"/>");

    void Write()
    {
        types.Append(XmlOut.Declaration)
            .Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">")
            .Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
            .Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>")
            .Append("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>");
        Override("/xl/workbook.xml", book.Project == null ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" : "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
        bookRelationships.Append(XmlOut.Declaration).Append("<Relationships xmlns=\"").Append(PackageRelationships).Append("\">");

        var sheetIds = new List<string>();
        var number = 0;
        for (var i = 0; i < book.Sheets.Count; i++)
            sheetIds.Add(tabs[i] < 0 ? "" : Sheet(book.Sheets[i], i, ref number));

        var externalIds = new List<string>();
        foreach (var (supBook, external) in externalNumbers.OrderBy(e => e.Value))
            externalIds.Add(ExternalLink(book.SupBooks[supBook], external));

        Entry("xl/theme/theme1.xml", themePart);
        Override("/xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
        BookRelationship("theme", "theme/theme1.xml");
        var stringsPart = StringsPart();
        Entry("xl/styles.xml", styles.Part());
        Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        BookRelationship("styles", "styles.xml");
        if (stringsPart != null)
        {
            Entry("xl/sharedStrings.xml", stringsPart);
            Override("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
            BookRelationship("sharedStrings", "sharedStrings.xml");
        }
        if (book.Project is { } project)
        {
            Entry("xl/vbaProject.bin", project);
            Override("/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject");
            BookRelationship("vbaProject", "vbaProject.bin", "http://schemas.microsoft.com/office/2006/relationships");
            var links = "";
            foreach (var (kind, bytes) in book.ProjectSignatures)
            {
                var (name, type) = VbaProject.PartOf(kind);
                Entry("xl/" + name + ".bin", bytes);
                Override("/xl/" + name + ".bin", "application/vnd.ms-office." + name);
                links += "<Relationship Id=\"rId" + ((int)kind + 1) + "\" Type=\"" + type + "\" Target=\"" + name + ".bin\"/>";
            }
            if (links.Length > 0)
                Entry("xl/_rels/vbaProject.bin.rels", XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships + "\">" + links + "</Relationships>");
        }
        Entry("xl/workbook.xml", WorkbookPart(sheetIds, externalIds));
        bookRelationships.Append("</Relationships>");
        Entry("xl/_rels/workbook.xml.rels", bookRelationships.ToString());
        types.Append("</Types>");
        Entry("[Content_Types].xml", types.ToString());
        Entry("_rels/.rels", XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships + "\"><Relationship Id=\"rId1\" Type=\""
                             + OfficeRelationships + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
    }

    int printerSettings;

    /// <summary>A sheet's printer settings (the DEVMODE structure of its PLS record) as a part of their own: its file name.</summary>
    string PrinterSettings(byte[] settings)
    {
        if (printerSettings == 0)
            types.Append("<Default Extension=\"bin\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings\"/>");
        var name = $"printerSettings{++printerSettings}.bin";
        Entry("xl/printerSettings/" + name, settings);
        return name;
    }

    readonly byte[] themePart;

    // ------------------------------------------------------------------------------------------------------------
    // The workbook part

    string WorkbookPart(List<string> sheetIds, List<string> externalIds)
    {
        var markup = new StringBuilder(XmlOut.Declaration);
        markup.Append("<workbook xmlns=\"").Append(Main).Append("\" xmlns:r=\"").Append(OfficeRelationships).Append("\">");
        markup.Append("<workbookPr");
        if (book.Date1904)
            markup.Append(" date1904=\"1\"");
        if (book.CodeName != null)
            markup.Append(" codeName=\"").Append(XmlOut.Escape(book.CodeName, attribute: true)).Append('"');
        if (book.Backup)
            markup.Append(" backupFile=\"1\"");
        if (book.HideObjects == 2)
            markup.Append(" showObjects=\"none\"");
        else if (book.HideObjects == 1)
            markup.Append(" showObjects=\"placeholders\"");
        if (book.RefreshAll)
            markup.Append(" refreshAllConnections=\"1\"");
        markup.Append("/>");
        if (book.StructureProtected || book.WindowsProtected)
        {
            markup.Append("<workbookProtection");
            if (book.BookPasswordHash != 0)
                markup.Append(" workbookPassword=\"").Append(book.BookPasswordHash.ToString("X4", CultureInfo.InvariantCulture)).Append('"');
            if (book.StructureProtected)
                markup.Append(" lockStructure=\"1\"");
            if (book.WindowsProtected)
                markup.Append(" lockWindows=\"1\"");
            markup.Append("/>");
        }
        markup.Append("<bookViews>");
        foreach (var window in book.Windows)
        {
            markup.Append("<workbookView xWindow=\"").Append(window.X).Append("\" yWindow=\"").Append(window.Y)
                .Append("\" windowWidth=\"").Append(window.Width).Append("\" windowHeight=\"").Append(window.Height).Append('"');
            if ((window.Flags & 0x01) != 0)
                markup.Append(" visibility=\"hidden\"");
            if ((window.Flags & 0x02) != 0)
                markup.Append(" minimized=\"1\"");
            if ((window.Flags & 0x08) == 0)
                markup.Append(" showHorizontalScroll=\"0\"");
            if ((window.Flags & 0x10) == 0)
                markup.Append(" showVerticalScroll=\"0\"");
            if ((window.Flags & 0x20) == 0)
                markup.Append(" showSheetTabs=\"0\"");
            if ((window.Flags & 0x40) != 0)
                markup.Append(" autoFilterDateGrouping=\"0\"");
            if (window.TabRatio != 600)
                markup.Append(" tabRatio=\"").Append(window.TabRatio).Append('"');
            if (window.FirstSheet > 0 && window.FirstSheet < book.Sheets.Count && Array.FindIndex(tabs, window.FirstSheet, t => t >= 0) is > 0 and var leftmost
                && tabs[leftmost] > 0)
                markup.Append(" firstSheet=\"").Append(tabs[leftmost]).Append('"');
            if (Active(window) is > 0 and var active && tabs[active] > 0)
                markup.Append(" activeTab=\"").Append(tabs[active]).Append('"');
            markup.Append("/>");
        }
        markup.Append("</bookViews>");

        markup.Append("<sheets>");
        for (var i = 0; i < book.Sheets.Count; i++)
        {
            var sheet = book.Sheets[i];
            if (tabs[i] < 0)
                continue;
            markup.Append("<sheet name=\"").Append(XmlOut.Escape(sheet.Name, attribute: true)).Append("\" sheetId=\"").Append(tabs[i] + 1).Append('"');
            if (sheet.State == 1)
                markup.Append(" state=\"hidden\"");
            else if (sheet.State == 2)
                markup.Append(" state=\"veryHidden\"");
            markup.Append(" r:id=\"").Append(sheetIds[i]).Append("\"/>");
        }
        markup.Append("</sheets>");
        if (externalIds.Count > 0)
        {
            markup.Append("<externalReferences>");
            foreach (var id in externalIds)
                markup.Append("<externalReference r:id=\"").Append(id).Append("\"/>");
            markup.Append("</externalReferences>");
        }
        DefinedNames(markup);
        Calculation(markup);
        markup.Append("</workbook>");
        return markup.ToString();
    }

    void DefinedNames(StringBuilder markup)
    {
        var written = new List<(string Name, int Sheet, string Markup)>();
        foreach (var name in book.Names)
        {
            if (name.Dropped)
                continue;
            var sheet = name.Sheet > 0 && name.Sheet <= book.Sheets.Count ? name.Sheet - 1 : -1;
            if (sheet >= 0 && tabs[sheet] < 0)
                continue;
            // A formula that cannot be read (one that names no entry of the list of sheets) is #N/A; one that calls a
            // function of macro sheets goes with the name where the workbook has none (measured).
            var formula = decoder.Text(name.Formula, FormulaPlace.Name, Math.Max(sheet, 0), 0, 0) ?? "#N/A";
            if (decoder.CallsMacro && !book.Sheets.Any(s => s.Type == 1 || s.Substream == 0x40))
                continue;
            var item = new StringBuilder("<definedName name=\"").Append(XmlOut.Escape(XString.Encode(FormulaParser.Filed(name.Name)), attribute: true)).Append('"');
            if (name.Comment is { Length: > 0 })
                item.Append(" comment=\"").Append(XmlOut.Escape(name.Comment, attribute: true)).Append('"');
            if (sheet >= 0)
                item.Append(" localSheetId=\"").Append(tabs[sheet]).Append('"');
            if (name.Hidden)
                item.Append(" hidden=\"1\"");
            if (name.Function)
                item.Append(" function=\"1\"");
            if (name.VisualBasic)
                item.Append(" vbProcedure=\"1\"");
            if (name.Macro)
                item.Append(" xlm=\"1\"");
            if (name.Group != 0)
                item.Append(" functionGroupId=\"").Append(name.Group).Append('"');
            if (name.KeyboardShortcut != 0)
                item.Append(" shortcutKey=\"").Append(XmlOut.Escape(((char)name.KeyboardShortcut).ToString(), attribute: true)).Append('"');
            if (name.Published)
                item.Append(" publishToServer=\"1\"");
            if (name.WorkbookParameter)
                item.Append(" workbookParameter=\"1\"");
            item.Append('>').Append(XmlOut.Escape(formula, attribute: false)).Append("</definedName>");
            written.Add((name.Name, sheet, item.ToString()));
        }
        if (written.Count == 0)
            return;
        markup.Append("<definedNames>");
        foreach (var item in written.OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase).ThenBy(n => n.Sheet))
            markup.Append(item.Markup);
        markup.Append("</definedNames>");
    }

    void Calculation(StringBuilder markup)
    {
        var first = book.Sheets.FirstOrDefault(s => s.CalcMode != null || s.CalcCount != null);
        markup.Append("<calcPr calcId=\"").Append(book.RecalcId ?? 191029).Append('"');
        if (first?.CalcMode == 0)
            markup.Append(" calcMode=\"manual\"");
        else if (first?.CalcMode == 2)
            markup.Append(" calcMode=\"autoNoTable\"");
        if (first?.CalcRefMode == 0)
            markup.Append(" refMode=\"R1C1\"");
        if (first?.CalcIterate == 1)
            markup.Append(" iterate=\"1\"");
        if (first?.CalcCount is { } count && count != 100)
            markup.Append(" iterateCount=\"").Append(count).Append('"');
        if (first?.CalcDelta is { } delta && delta != 0.001)
            markup.Append(" iterateDelta=\"").Append(delta.ToString("R", CultureInfo.InvariantCulture)).Append('"');
        if (book.PrecisionAsDisplayed)
            markup.Append(" fullPrecision=\"0\"");
        if (first?.CalcSaveRecalc == 0)
            markup.Append(" calcOnSave=\"0\"");
        if (book.ForceFullCalculation)
            markup.Append(" forceFullCalc=\"1\"");
        if (book.MultiThreaded == false)
            markup.Append(" concurrentCalc=\"0\"");
        if (book.ThreadCount is { } threads)
            markup.Append(" concurrentManualCount=\"").Append(threads).Append('"');
        if (book.Uncalced)
            markup.Append(" fullCalcOnLoad=\"1\"");
        markup.Append("/>");
    }

    // ------------------------------------------------------------------------------------------------------------
    // Shared strings

    /// <summary>The number of a text a cell holds itself among the shared strings.</summary>
    int Label(string text)
    {
        if (labels.TryGetValue(text, out var index))
            return index;
        strings.Add(new XlsString(text, null, null));
        labels[text] = strings.Count - 1;
        return strings.Count - 1;
    }

    byte[]? StringsPart()
    {
        if (strings.Count == 0)
            return null;
        var markup = new XmlOut();
        markup.Raw(XmlOut.Declaration).Raw("<sst xmlns=\"").Raw(Main).Raw("\"");
        markup.Attribute("count", stringUses).Attribute("uniqueCount", strings.Count).Raw(">");
        foreach (var text in strings)
        {
            markup.Raw("<si>");
            RichText(markup, text.Text, text.Runs);
            if (text.Phonetic != null)
                Phonetic(markup, text);
            markup.Raw("</si>");
        }
        markup.Raw("</sst>");
        return markup.ToArray();
    }

    int stringUses;

    /// <summary>A text with its formatting runs: the part before the first run plain, each run with its font.</summary>
    void RichText(XmlOut markup, string text, (int At, int Font)[]? runs)
    {
        if (runs is not { Length: > 0 })
        {
            Text(markup, text);
            return;
        }
        var ordered = runs.Where(r => r.At >= 0 && r.At < text.Length).OrderBy(r => r.At).ToList();
        if (ordered.Count == 0)
        {
            Text(markup, text);
            return;
        }
        if (ordered[0].At > 0)
        {
            markup.Raw("<r>");
            Text(markup, text[..ordered[0].At]);
            markup.Raw("</r>");
        }
        for (var i = 0; i < ordered.Count; i++)
        {
            var start = ordered[i].At;
            var end = i + 1 < ordered.Count ? ordered[i + 1].At : text.Length;
            if (end <= start)
                continue;
            markup.Raw("<r>").Raw(styles.FontMarkup(styles.Font(ordered[i].Font), null, null, "rPr"));
            Text(markup, text[start..end]);
            markup.Raw("</r>");
        }
    }

    static void Text(XmlOut markup, string text)
    {
        var encoded = XString.Encode(text);
        markup.Raw(Spaced(encoded) ? "<t xml:space=\"preserve\">" : "<t>");
        markup.Text(encoded).Raw("</t>");
    }

    /// <summary>Whether a text begins or ends with white space, which XML keeps only where it is told to.</summary>
    static bool Spaced(string text) => text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]));

    // ------------------------------------------------------------------------------------------------------------
    // External workbooks

    string ExternalLink(XlsSupBook supBook, int number)
    {
        var part = $"xl/externalLinks/externalLink{number}.xml";
        var markup = new StringBuilder(XmlOut.Declaration);
        markup.Append("<externalLink xmlns=\"").Append(Main).Append("\" xmlns:r=\"").Append(OfficeRelationships).Append("\"><externalBook r:id=\"rId1\">");
        if (supBook.Sheets.Count > 0)
        {
            markup.Append("<sheetNames>");
            foreach (var sheet in supBook.Sheets)
                markup.Append("<sheetName val=\"").Append(XmlOut.Escape(XString.Encode(sheet), attribute: true)).Append("\"/>");
            markup.Append("</sheetNames>");
        }
        var names = supBook.Names.Where(n => !n.IsDde && !n.IsOle && n.Name.Length > 0).ToList();
        if (names.Count > 0)
        {
            markup.Append("<definedNames>");
            foreach (var name in names)
            {
                markup.Append("<definedName name=\"").Append(XmlOut.Escape(XString.Encode(name.Name), attribute: true)).Append('"');
                if (name.Sheet > 0)
                    markup.Append(" sheetId=\"").Append(name.Sheet - 1).Append('"');
                markup.Append("/>");
            }
            markup.Append("</definedNames>");
        }
        if (supBook.Cache.Count > 0)
        {
            markup.Append("<sheetDataSet>");
            foreach (var (sheet, cells) in supBook.Cache.OrderBy(c => c.Key))
            {
                markup.Append("<sheetData sheetId=\"").Append(sheet).Append("\">");
                foreach (var row in cells.GroupBy(c => c.Row).OrderBy(g => g.Key))
                {
                    markup.Append("<row r=\"").Append(row.Key + 1).Append("\">");
                    foreach (var (r, c, value) in row.OrderBy(c => c.Column))
                    {
                        markup.Append("<cell r=\"").Append(A1(r, c)).Append('"');
                        switch (value)
                        {
                            case double d:
                                markup.Append("><v>").Append(d.ToString("R", CultureInfo.InvariantCulture)).Append("</v></cell>");
                                break;
                            case string s:
                                markup.Append(" t=\"str\"><v>").Append(XmlOut.Escape(XString.Encode(s), attribute: false)).Append("</v></cell>");
                                break;
                            case bool b:
                                markup.Append(" t=\"b\"><v>").Append(b ? '1' : '0').Append("</v></cell>");
                                break;
                            case XlsError e:
                                markup.Append(" t=\"e\"><v>").Append(((CellError)e.Code).Text()).Append("</v></cell>");
                                break;
                            default:
                                markup.Append("/>");
                                break;
                        }
                    }
                    markup.Append("</row>");
                }
                markup.Append("</sheetData>");
            }
            markup.Append("</sheetDataSet>");
        }
        markup.Append("</externalBook></externalLink>");
        Entry(part, markup.ToString());
        Override("/" + part, "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
        var target = XmlOut.Escape(ExternalPath(supBook.Path), attribute: true);
        Entry($"xl/externalLinks/_rels/externalLink{number}.xml.rels", XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships
            + "\"><Relationship Id=\"rId1\" Type=\"" + OfficeRelationships + "/externalLinkPath\" Target=\"" + target + "\" TargetMode=\"External\"/></Relationships>");
        return BookRelationship("externalLink", $"externalLinks/externalLink{number}.xml");
    }

    /// <summary>
    /// The path of an external workbook from the encoded form of a SUPBOOK record ([MS-XLS] 2.5.277 VirtPath): a
    /// drive, the same drive, folders down and up, given by characters below a blank. As Excel has it in a package:
    /// file:/// before drives and servers, folders of others parted by /, blanks as %20.
    /// </summary>
    internal static string ExternalPath(string encoded)
    {
        if (encoded.Length == 0)
            return encoded;
        // The first \u0001 says only that the path is encoded. How it begins says one more character below a blank; without one
        // it begins beside the workbook (measured: \u0001refs\u0003airport.xls is refs/airport.xls there).
        var said = encoded.Length > 1 && encoded[0] == '\u0001';
        if (said)
            encoded = encoded[1..];
        var path = new StringBuilder();
        var at = 0;
        if (encoded[0] == '\u0001')
        {
            at = 1;
            if (at < encoded.Length)
            {
                var drive = encoded[at++];
                if (drive == '@')
                    path.Append(@"\\");
                else
                    path.Append(drive).Append(":\\");
            }
        }
        else if (encoded[0] == '\u0002')
        {
            at = 1;
            path.Append('\\');
        }
        else if (encoded[0] == '\u0005')
        {
            // A URL or a long name as it is, its length in the next character.
            at = Math.Min(encoded.Length, 2);
        }
        for (; at < encoded.Length; at++)
        {
            var c = encoded[at];
            switch (c)
            {
                case '\u0003':
                    path.Append('\\');
                    break;
                case '\u0004':
                    path.Append("..\\");
                    break;
                case '\u0006' or '\u0007' or '\u0008':
                    break;
                default:
                    // Other characters below a blank are damage.
                    if (c >= ' ')
                        path.Append(c);
                    break;
            }
        }
        return said ? Address(path.ToString()) : path.ToString();
    }

    /// <summary>A path of the system as the address of a file, as packages have it: file:/// before drives and servers, some characters by their numbers.</summary>
    internal static string Address(string text)
    {
        if (text.Contains("://", StringComparison.Ordinal))
            return text.Replace('\\', '/').Replace(" ", "%20");
        text = text.Replace("%", "%25").Replace(" ", "%20").Replace("#", "%23");
        return text.Length > 2 && text[1] == ':' || text.StartsWith(@"\\", StringComparison.Ordinal) ? "file:///" + text : text.Replace('\\', '/');
    }

    // ------------------------------------------------------------------------------------------------------------
    // Sheets

    string Sheet(XlsSheet sheet, int index, ref int number)
    {
        number++;
        string folder, type, relationshipType;
        if (sheet.Substream == 0x40 || sheet.Type == 1)
            (folder, type, relationshipType) = ("macrosheets", "application/vnd.ms-excel.macrosheet+xml", "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet");
        else if (sheet.Dialog)
            (folder, type, relationshipType) = ("dialogsheets", "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml", OfficeRelationships + "/dialogsheet");
        else if (sheet.Type == 2 || sheet.Substream == 0x20)
            (folder, type, relationshipType) = ("chartsheets", "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml", OfficeRelationships + "/chartsheet");
        else
            (folder, type, relationshipType) = ("worksheets", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", OfficeRelationships + "/worksheet");
        var part = $"xl/{folder}/sheet{number}.xml";
        var writer = new XlsxSheet(this, sheet, index, $"{folder}/_rels/sheet{number}.xml.rels");
        Entry(part, writer.Part(folder));
        Override("/" + part, type);
        writer.WriteRelated(number);
        var id = "rId" + ++relationship;
        bookRelationships.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(relationshipType).Append("\" Target=\"")
            .Append(folder).Append("/sheet").Append(number).Append(".xml\"/>");
        return id;
    }

    /// <summary>The writing of one sheet: its part, and the parts it has (notes, their drawing, hyperlinks' targets).</summary>
    sealed partial class XlsxSheet(XlsxParts owner, XlsSheet sheet, int index, string relationshipsPart)
    {
        readonly StringBuilder relationships = new();
        int relationshipCount;
        readonly List<(XlsNote Note, string Text, (int At, int Font)[]? Runs)> notes = [];

        string Relationship(string type, string target, bool external = false)
        {
            var id = "rId" + ++relationshipCount;
            relationships.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(type).Append("\" Target=\"")
                .Append(XmlOut.Escape(target, attribute: true)).Append('"');
            if (external)
                relationships.Append(" TargetMode=\"External\"");
            relationships.Append("/>");
            return id;
        }

        public byte[] Part(string folder)
        {
            var markup = new XmlOut();
            markup.Raw(XmlOut.Declaration);
            if (folder == "chartsheets")
            {
                ChartSheet(markup);
                return markup.ToArray();
            }
            var root = folder == "macrosheets" ? "xm:macrosheet" : folder == "dialogsheets" ? "dialogsheet" : "worksheet";
            markup.Raw("<").Raw(root).Raw(" xmlns=\"").Raw(Main).Raw("\" xmlns:r=\"").Raw(OfficeRelationships).Raw("\"");
            if (root == "xm:macrosheet")
                markup.Raw(" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"");
            markup.Raw(">");
            SheetProperties(markup);
            // A dialog has no cells: only how its grid is spaced.
            var cells = root == "dialogsheet" ? [] : Settled(Cells());
            if (root != "dialogsheet")
                Dimension(markup, cells);
            Views(markup);
            Format(markup);
            if (root != "dialogsheet")
            {
                Columns(markup);
                SheetData(markup, cells);
            }
            // Excel calculates such a sheet when it opens the file; its own .xlsx of it says so for one sheet in six (measured).
            if (sheet.Uncalculated && sheet.Cells.Exists(c => c.Formula != null))
                markup.Raw("<sheetCalcPr fullCalcOnLoad=\"1\"/>");
            Protection(markup);
            ProtectedRanges(markup);
            AutoFilter(markup);
            if (sheet.Sorts.Find(s => s.Owner == 0) is { } sort)
                SortState(markup, sort);
            Merged(markup);
            Phonetic(markup);
            ConditionalFormats(markup);
            Validations(markup);
            Hyperlinks(markup);
            Printing(markup);
            IgnoredErrors(markup);
            if (DrawingPart() is { } drawing)
                markup.Raw("<drawing r:id=\"").Raw(drawing).Raw("\"/>");
            if (OldDrawing() is { } old)
                markup.Raw("<legacyDrawing r:id=\"").Raw(old).Raw("\"/>");
            if (HeaderDrawing() is { } header)
                markup.Raw("<legacyDrawingHF r:id=\"").Raw(header).Raw("\"/>");
            if (Background() is { } background)
                markup.Raw("<picture r:id=\"").Raw(background).Raw("\"/>");
            markup.Raw(EmbeddedObjects()).Raw(Controls());
            Extensions(markup);
            markup.Raw("</").Raw(root).Raw(">");
            return markup.ToArray();
        }

        void SheetProperties(XmlOut markup)
        {
            var properties = new StringBuilder();
            if (sheet.CodeName != null)
                properties.Append(" codeName=\"").Append(XmlOut.Escape(sheet.CodeName, attribute: true)).Append('"');
            if (sheet.FilterMode)
                properties.Append(" filterMode=\"1\"");
            var inner = new StringBuilder();
            if (sheet.TabColor is { } full)
                XlsxStyles.Color(inner, "tabColor", full);
            else if (sheet.TabColorIndex is { } tab && tab != 0x7F && tab != 64)
                inner.Append("<tabColor indexed=\"").Append(tab).Append("\"/>");
            var outline = new StringBuilder();
            if ((sheet.WsBool & 0x0020) != 0)
                outline.Append(" applyStyles=\"1\"");
            if ((sheet.WsBool & 0x0040) == 0)
                outline.Append(" summaryBelow=\"0\"");
            if ((sheet.WsBool & 0x0080) == 0)
                outline.Append(" summaryRight=\"0\"");
            if (outline.Length > 0)
                inner.Append("<outlinePr").Append(outline).Append("/>");
            if ((sheet.WsBool & 0x0101) != 0x0001)
                inner.Append("<pageSetUpPr").Append((sheet.WsBool & 0x0001) == 0 ? " autoPageBreaks=\"0\"" : "").Append((sheet.WsBool & 0x0100) != 0 ? " fitToPage=\"1\"" : "").Append("/>");
            if (properties.Length == 0 && inner.Length == 0)
                return;
            markup.Raw("<sheetPr").Raw(properties.ToString());
            if (inner.Length == 0)
                markup.Raw("/>");
            else
                markup.Raw(">").Raw(inner.ToString()).Raw("</sheetPr>");
        }

        /// <summary>The cells in order of rows and columns, the last record of a cell the one that counts.</summary>
        List<XlsCell> Cells()
        {
            var cells = new List<XlsCell>(sheet.Cells.Count);
            var order = new int[sheet.Cells.Count];
            for (var i = 0; i < order.Length; i++)
                order[i] = i;
            var list = sheet.Cells;
            System.Array.Sort(order, (a, b) =>
            {
                var compare = list[a].Row.CompareTo(list[b].Row);
                if (compare == 0)
                    compare = list[a].Column.CompareTo(list[b].Column);
                return compare == 0 ? a.CompareTo(b) : compare;
            });
            foreach (var i in order)
            {
                var cell = list[i];
                if (cells.Count > 0 && cells[^1].Row == cell.Row && cells[^1].Column == cell.Column)
                    cells[^1] = cell;
                else
                    cells.Add(cell);
            }
            return cells;
        }

        void Dimension(XmlOut markup, List<XlsCell> cells)
        {
            if (cells.Count == 0)
            {
                markup.Raw("<dimension ref=\"A1\"/>");
                return;
            }
            int top = int.MaxValue, bottom = 0, left = int.MaxValue, right = 0;
            foreach (var cell in cells)
            {
                top = Math.Min(top, cell.Row);
                bottom = Math.Max(bottom, cell.Row);
                left = Math.Min(left, cell.Column);
                right = Math.Max(right, cell.Column);
            }
            var reference = top == bottom && left == right ? A1(top, left) : A1(top, left) + ":" + A1(bottom, right);
            markup.Raw("<dimension ref=\"").Raw(reference).Raw("\"/>");
        }

        void Views(XmlOut markup)
        {
            markup.Raw("<sheetViews>");
            for (var i = 0; i < owner.book.Windows.Count && (i == 0 || i < sheet.Views.Count); i++)
                View(markup, i, i < sheet.Views.Count ? sheet.Views[i] : new XlsView());
            markup.Raw("</sheetViews>");
        }

        void View(XmlOut markup, int number, XlsView view)
        {
            var window = owner.book.Windows[number];
            var flags = view.Flags;
            markup.Raw("<sheetView");
            // The workbook's windows locked lock each sheet's (measured).
            if (owner.book.WindowsProtected)
                markup.Raw(" windowProtection=\"1\"");
            if ((flags & 0x0002) == 0)
                markup.Raw(" showGridLines=\"0\"");
            if ((flags & 0x0004) == 0)
                markup.Raw(" showRowColHeaders=\"0\"");
            if ((flags & 0x0010) == 0)
                markup.Raw(" showZeros=\"0\"");
            if ((flags & 0x0040) != 0)
                markup.Raw(" rightToLeft=\"1\"");
            // A sheet nobody sees is not selected; the one shown is (measured: a file whose active sheet is hidden).
            var shown = owner.Active(window) == owner.book.Sheets.IndexOf(sheet);
            if (shown || (flags & 0x0200) != 0 && sheet.State == 0)
                markup.Raw(" tabSelected=\"1\"");
            if ((flags & 0x0001) != 0)
                markup.Raw(" showFormulas=\"1\"");
            if ((flags & 0x0080) == 0)
                markup.Raw(" showOutlineSymbols=\"0\"");
            if (view.RulerHidden)
                markup.Raw(" showRuler=\"0\"");
            // Color 64 is the one grid lines have by themselves.
            if ((flags & 0x0020) == 0 && view.GridColor != 64)
            {
                markup.Raw(" defaultGridColor=\"0\"");
                markup.Attribute("colorId", view.GridColor);
            }
            if (view.WhitespaceHidden)
                markup.Raw(" showWhiteSpace=\"0\"");
            if ((flags & 0x0800) != 0)
                markup.Raw(" view=\"pageBreakPreview\"");
            else if (view.PageLayoutView)
                markup.Raw(" view=\"pageLayout\"");
            if (view.TopRow != 0 || view.LeftColumn != 0)
                markup.Attribute("topLeftCell", A1(Math.Min(view.TopRow, 65535), Math.Min(view.LeftColumn, 255)));
            if (view.Zoom is { } zoom && zoom != 100)
                markup.Attribute("zoomScale", zoom);
            if (view.ZoomNormal != 0)
                markup.Attribute("zoomScaleNormal", view.ZoomNormal);
            if (view.ZoomPageBreak != 0 && view.ZoomPageBreak != 60)
                markup.Attribute("zoomScaleSheetLayoutView", view.ZoomPageBreak);
            if (view.PageLayoutZoom is { } layout && layout != 0 && layout != 100)
                markup.Attribute("zoomScalePageLayoutView", layout);
            markup.Attribute("workbookViewId", number);
            markup.Raw(">");
            var (x, y) = (0, 0);
            if (view.Pane is { } pane)
            {
                var frozen = (flags & 0x0008) != 0;
                (x, y) = (pane.X, pane.Y);
                // A window split beyond its edge is not split (measured with a split at 65,535 of a window 8,224 high).
                if (!frozen)
                    (x, y) = (x < window.Width ? x : 0, y < window.Height ? y : 0);
                if (x != 0 || y != 0)
                {
                    markup.Raw("<pane");
                    if (x != 0)
                        markup.Attribute("xSplit", x);
                    if (y != 0)
                        markup.Attribute("ySplit", y);
                    // Of a window split one way only the record's cell counts for that way; the other is the first (measured: BM3
                    // of files that split rows is A3, also where the window begins at column C).
                    markup.Attribute("topLeftCell", A1(y != 0 ? Math.Min(pane.TopRow, 65535) : 0, x != 0 ? Math.Min(pane.LeftColumn, 255) : 0));
                    var active = pane.Active & 3;
                    // The top left pane is the one active unless the file says otherwise (measured: left out).
                    if (active != 3)
                        markup.Attribute("activePane", PaneName(active));
                    if (frozen)
                        markup.Raw((flags & 0x0100) != 0 ? " state=\"frozen\"" : " state=\"frozenSplit\"");
                    markup.Raw("/>");
                }
            }
            // Each pane has a selection: one the file does not tell of that of the first pane, and that A1 (measured).
            var first = (Row: 0, Column: 0, Index: 0, Ranges: new List<(int Row1, int Row2, int Column1, int Column2)> { (0, 0, 0, 0) });
            // That of the active pane of the first window is of the merged cells as a whole: 5 of 5, none of 19 others (measured).
            var used = number > 0 ? -1 : view.Pane is { } split && (x != 0 || y != 0) ? split.Active & 3 : 3;
            foreach (var paneNumber in new[] { 3, 1, 2, 0 })
            {
                if (paneNumber != 3 && !(paneNumber == 1 ? x != 0 : paneNumber == 2 ? y != 0 : x != 0 && y != 0))
                    continue;
                // A selection that does not hold its active cell is none (measured).
                var selected = view.Selections.FindLast(s => (s.Pane & 3) == paneNumber
                    && s.Ranges.Exists(r => r.Row1 <= s.Row && r.Row2 >= s.Row && r.Column1 <= s.Column && r.Column2 >= s.Column));
                var (row, column, index, ranges) = selected.Ranges == null ? first : (selected.Row, selected.Column, selected.Index, selected.Ranges);
                if (paneNumber == 3)
                    first = (row, column, index, ranges);
                var activeCell = A1(Math.Min(row, 65535), Math.Min(column, 255));
                var sqref = string.Join(" ", ranges.Select(r => Selected(r, paneNumber == used)));
                // A selection that says nothing but A1 in the top left pane Excel leaves out (measured).
                if (paneNumber == 3 && activeCell == "A1" && sqref == "A1")
                    continue;
                markup.Raw("<selection");
                if (paneNumber != 3)
                    markup.Attribute("pane", PaneName(paneNumber));
                // A1 is what Excel leaves out (measured).
                if (activeCell != "A1")
                    markup.Attribute("activeCell", activeCell);
                if (index > 0 && index < ranges.Count)
                    markup.Attribute("activeCellId", index);
                if (sqref != "A1")
                    markup.Attribute("sqref", sqref);
                markup.Raw("/>");
            }
            markup.Raw("</sheetView>");
        }

        /// <summary>
        /// A selected range as Excel has it: to the last of the 65,536 rows where it goes to the last of the 16,384 of
        /// Excel 95 and older, and one it finds by itself with the merged cells it touches as a whole (measured).
        /// </summary>
        string Selected((int Row1, int Row2, int Column1, int Column2) range, bool grows)
        {
            var (row1, row2, column1, column2) = range;
            if (row1 == 0 && row2 == 16383)
                row2 = 65535;
            // Each round takes at least one more merged cell in; a file made to need thousands of them gets what a hundred give.
            var grown = grows;
            for (var round = 0; grown && round < 100; round++)
            {
                grown = false;
                foreach (var merged in sheet.Merged)
                {
                    if (merged.Row1 > row2 || merged.Row2 < row1 || merged.Column1 > column2 || merged.Column2 < column1
                        || merged.Row1 >= row1 && merged.Row2 <= row2 && merged.Column1 >= column1 && merged.Column2 <= column2)
                        continue;
                    (row1, row2, column1, column2) = (Math.Min(row1, merged.Row1), Math.Max(row2, merged.Row2), Math.Min(column1, merged.Column1), Math.Max(column2, merged.Column2));
                    grown = true;
                }
            }
            return Range(row1, column1, row2, column2);
        }

        static string PaneName(int pane) => pane switch
        {
            0 => "bottomRight",
            1 => "topRight",
            2 => "bottomLeft",
            _ => "topLeft",
        };

        static string Range(int row1, int column1, int row2, int column2)
        {
            row1 = Math.Min(row1, 65535);
            row2 = Math.Min(row2, 65535);
            column1 = Math.Min(column1, 255);
            column2 = Math.Min(column2, 255);
            return row1 == row2 && column1 == column2 ? A1(row1, column1) : A1(row1, column1) + ":" + A1(row2, column2);
        }

        /// <summary>The default column width and row height of the sheet.</summary>
        void Format(XmlOut markup)
        {
            if (Silent)
                return;
            markup.Raw("<sheetFormatPr");
            if (sheet.DefaultColumnWidth is { } digits and not 8)
                markup.Attribute("baseColWidth", digits);
            // The default width is written where it is not the one Excel makes of the base width (measured).
            if (DefaultWidth() is var width && width != ComputedWidth())
                markup.Attribute("defaultColWidth", width / 256.0);
            markup.Raw(" defaultRowHeight=\"").Raw(Points(DefaultRow)).Raw("\"");
            if (sheet.DefaultRowCustom)
                markup.Raw(" customHeight=\"1\"");
            if (sheet.DefaultRowHidden)
                markup.Raw(" zeroHeight=\"1\"");
            if (sheet.DefaultThickTop)
                markup.Raw(" thickTop=\"1\"");
            if (sheet.DefaultThickBottom)
                markup.Raw(" thickBottom=\"1\"");
            if (RowLevel > 0)
                markup.Attribute("outlineLevelRow", RowLevel);
            if (ColumnLevel > 0)
                markup.Attribute("outlineLevelCol", ColumnLevel);
            markup.Raw("/>");
        }

        int RowLevel => sheet.Rows.Values.Select(r => r.Level).DefaultIfEmpty(0).Max();

        int ColumnLevel => sheet.Columns.Select(c => c.Level).DefaultIfEmpty(0).Max();

        /// <summary>
        /// Whether the sheet says nothing of the size of its columns and rows, as other programs leave it out: they are
        /// then those of a new sheet of the user's Excel, ten digits wide in a German one, eight elsewhere (measured).
        /// </summary>
        bool Silent => sheet.DefaultColumnWidth == null && sheet.BaseColumnWidth == null && !sheet.Columns.Exists(c => c.Last > 255)
                       && !sheet.DefaultRowCustom && !sheet.DefaultRowHidden && !sheet.DefaultThickTop && !sheet.DefaultThickBottom
                       && RowLevel == 0 && ColumnLevel == 0;

        int? emptyRow;

        /// <summary>
        /// The height Excel gives rows that hold nothing, in twentieths of a point: that of the highest line of all the
        /// columns' formats, whatever the file says of it (measured: 300 with Calibri of 11 points, 255 in the sheets of the
        /// same workbook whose columns all have Arial of 10, 285 where some of them have Tahoma of 11).
        /// </summary>
        int EmptyRow
        {
            get
            {
                if (emptyRow is { } known)
                    return known;
                var (above, below, whole, next) = (0, 0, 0, 0);
                void Count(int xf)
                {
                    var line = owner.styles.Line(xf);
                    if (line.Bottom)
                        (above, below) = (Math.Max(above, line.Above), Math.Max(below, line.Below));
                    else
                        whole = Math.Max(whole, line.Above + line.Below);
                }
                foreach (var column in sheet.Columns.OrderBy(c => c.First))
                {
                    if (column.First > next)
                        Count(-1);
                    Count(column.Xf);
                    next = Math.Max(next, column.Last + 1);
                }
                if (next < 256)
                    Count(-1);
                emptyRow = Math.Max(above + below, whole) * 15;
                return emptyRow.Value;
            }
        }

        /// <summary>The height of the rows the sheet says nothing of, in twentieths of a point: that of empty ones, unless the user has set another.</summary>
        int DefaultRow => sheet.DefaultRowCustom && sheet.DefaultRowHeight >= 0 ? sheet.DefaultRowHeight : EmptyRow;

        /// <summary>
        /// Whether the heights of rows nobody set are the ones Excel shows. It takes them from a file of Excel's own whose
        /// default height is the one it finds itself, so that the fonts, the screen and Excel's version were as they are
        /// now; the rows of all others it fits to their contents again (measured: 2,591 of 3,029 such rows in 135 files
        /// kept where both are so, 2 of 53,900 in 230 files where one is not). Rows without a height are fitted when they are asked for.
        /// </summary>
        bool Fitted => sheet.DefaultRowCustom || owner.book.ByExcel && sheet.DefaultRowHeight == EmptyRow;

        /// <summary>The height a row has of its own, in twentieths of a point; -1 for one whose contents give it.</summary>
        int HeightOf(XlsRow row) => row.Height >= 0 && (row.CustomHeight || Fitted && row.Height != DefaultRow) ? row.Height : -1;

        /// <summary>
        /// A height in points: Excel keeps heights in quarters of a pixel of a screen of 96 dots per inch and writes them in
        /// twentieths of a point, rounded up, at most 409.6 points (measured: 264, 257 and 40 are 263, 259 and 42).
        /// </summary>
        static string Points(int height) =>
            (Math.Min(Math.Ceiling(Math.Round(height / 3.75, MidpointRounding.AwayFromZero) * 3.75), 8192) / 20).ToString(CultureInfo.InvariantCulture);

        /// <summary>
        /// The width of a column the sheet says nothing of, in 256ths of a character: that of the columns to the
        /// sheet's end (as Excel saves the default width it cannot say otherwise), else the one the sheet gives; -1 where
        /// it gives none.
        /// </summary>
        int DefaultWidth() =>
            sheet.Columns.FirstOrDefault(c => c.Last > 255) is { } rest ? rest.Width
            : sheet.BaseColumnWidth is { } width ? (int)Math.Round(width * 256) : Silent ? -1 : ComputedWidth();

        /// <summary>
        /// The width Excel gives a column of a sheet that says no more than its base width, in 256ths of a character:
        /// so many digits of the default font with its margin, rounded up to eight pixels, in digits again.
        /// </summary>
        int ComputedWidth()
        {
            var font = owner.styles.Normal;
            var digit = owner.fonts.Measurer.Font(font.Name, font.Size, font.Bold, font.Italic).DigitWidth;
            var pixels = Worksheet.BasePixels(sheet.DefaultColumnWidth ?? 8, digit);
            return (int)(pixels * 256L / digit);
        }

        void Columns(XmlOut markup)
        {
            // Columns that say no more than the sheet's defaults are left out, as Excel leaves them (measured).
            var columns = sheet.Columns.Where(c => !Plain(c)).OrderBy(c => c.First).ToList();
            if (columns.Count == 0)
                return;
            markup.Raw("<cols>");
            foreach (var column in columns)
            {
                markup.Raw("<col");
                markup.Attribute("min", column.First + 1);
                // A last column past the sheet's (256) stands for all columns to the end, as Excel reads it (measured).
                markup.Attribute("max", column.Last > 255 ? Grid.Columns : column.Last + 1);
                // BIFF2 tells the formats of columns apart from their widths: one without a width has the sheet's.
                markup.Attribute("width", (column.Width >= 0 ? column.Width : DefaultWidth() is >= 0 and var standard ? standard : ComputedWidth()) / 256.0);
                var style = owner.styles.Cell(column.Xf);
                if (style != 0)
                    markup.Attribute("style", style);
                // The columns to the sheet's end have the default width, not one of their own (measured).
                var rest = column.Last > 255;
                if (column.Hidden)
                    markup.Raw(" hidden=\"1\"");
                if (column.BestFit)
                    markup.Raw(" bestFit=\"1\"");
                // A width other than the default is one of the column's own, whatever the file says (measured).
                if (!rest && (column.Custom || column.Width >= 0 && column.Width != DefaultWidth()))
                    markup.Raw(" customWidth=\"1\"");
                if (column.Phonetic)
                    markup.Raw(" phonetic=\"1\"");
                if (column.Level > 0)
                    markup.Attribute("outlineLevel", column.Level);
                if (column.Collapsed && !rest)
                    markup.Raw(" collapsed=\"1\"");
                markup.Raw("/>");
            }
            markup.Raw("</cols>");
        }

        bool Plain(XlsColumn column) =>
            owner.styles.Cell(column.Xf) == 0 && !column.Hidden && column.Level == 0
            && (column.Last > 255 || !column.Collapsed && !column.Custom && !column.BestFit && (column.Width < 0 || column.Width == DefaultWidth()));

        void SheetData(XmlOut markup, List<XlsCell> cells)
        {
            markup.Raw("<sheetData>");
            var rows = new SortedSet<int>(sheet.Rows.Keys);
            rows.UnionWith(rowStyles.Keys);
            foreach (var cell in cells)
                rows.Add(cell.Row);
            var at = 0;
            foreach (var r in rows)
            {
                var start = at;
                while (at < cells.Count && cells[at].Row == r)
                    at++;
                sheet.Rows.TryGetValue(r, out var row);
                var formatted = rowStyles.TryGetValue(r, out var rowStyle);
                if (start == at && !formatted && !Worth(row))
                    continue;
                markup.Raw("<row r=\"").Number(r + 1).Raw("\"");
                if (start < at)
                    markup.Raw(" spans=\"").Number(cells[start].Column + 1).Raw(":").Number(cells[at - 1].Column + 1).Raw("\"");
                if (formatted)
                    markup.Attribute("s", rowStyle).Raw(" customFormat=\"1\"");
                if (row != null)
                {
                    if (HeightOf(row) is >= 0 and var height)
                        markup.Raw(" ht=\"").Raw(Points(height)).Raw("\"");
                    if (row.Hidden)
                        markup.Raw(" hidden=\"1\"");
                    if (row.CustomHeight)
                        markup.Raw(" customHeight=\"1\"");
                    if (row.Level > 0)
                        markup.Attribute("outlineLevel", row.Level);
                    if (row.Collapsed)
                        markup.Raw(" collapsed=\"1\"");
                    if (row.ThickTop)
                        markup.Raw(" thickTop=\"1\"");
                    if (row.ThickBottom)
                        markup.Raw(" thickBot=\"1\"");
                    if (row.Phonetic)
                        markup.Raw(" ph=\"1\"");
                }
                if (start == at)
                {
                    markup.Raw("/>");
                    continue;
                }
                markup.Raw(">");
                for (var i = start; i < at; i++)
                    Cell(markup, cells[i]);
                markup.Raw("</row>");
            }
            markup.Raw("</sheetData>");
        }

        bool Worth(XlsRow? row) =>
            row != null && (row.Hidden || row.CustomHeight || row.Level > 0 || row.Collapsed || row.ThickTop || row.ThickBottom || HeightOf(row) >= 0);

        void Cell(XmlOut markup, XlsCell cell)
        {
            markup.Raw("<c r=\"").Raw(A1(cell.Row, cell.Column)).Raw("\"");
            var style = owner.styles.Cell(cell.Xf);
            if (style != 0)
                markup.Attribute("s", style);
            switch (cell.Kind)
            {
                case XlsValue.Blank:
                    markup.Raw("/>");
                    return;
                case XlsValue.Number:
                    // What is no number is the error of one (measured).
                    if (double.IsFinite(cell.Number))
                        markup.Raw("><v>").Number(cell.Number).Raw("</v></c>");
                    else
                        markup.Raw(" t=\"e\"><v>#NUM!</v></c>");
                    return;
                case XlsValue.Text:
                    {
                        var index = cell.Index >= 0 ? cell.Index : owner.Label(cell.Text ?? "");
                        owner.stringUses++;
                        markup.Raw(" t=\"s\"><v>").Number(index).Raw("</v></c>");
                        return;
                    }
                case XlsValue.Logical:
                    markup.Raw(" t=\"b\"><v>").Raw(cell.Index != 0 ? "1" : "0").Raw("</v></c>");
                    return;
                case XlsValue.Error:
                    markup.Raw(" t=\"e\"><v>").Raw(((CellError)cell.Index).Text()).Raw("</v></c>");
                    return;
            }
            var formula = cell.Formula!;
            var (kind, text) = formula.ValueKind switch
            {
                1 or 4 => ("str", formula.Text ?? ""),
                2 => ("b", formula.Code != 0 ? "1" : "0"),
                3 => ("e", ((CellError)formula.Code).Text()),
                _ => double.IsFinite(formula.Number) ? ("n", null) : ("e", "#NUM!"),
            };
            if (kind != "n")
                markup.Raw(" t=\"").Raw(kind).Raw("\"");
            markup.Raw(">");
            FormulaElement(markup, cell, formula);
            if (kind == "n")
                markup.Raw("<v>").Number(formula.Number).Raw("</v>");
            else
            {
                var encoded = XString.Encode(text!);
                markup.Raw(Spaced(encoded) ? "<v xml:space=\"preserve\">" : "<v>").Text(encoded).Raw("</v>");
            }
            markup.Raw("</c>");
        }

        /// <summary>The formula of a cell: its own, the shared formula it uses, the array formula it anchors, the data table it begins.</summary>
        void FormulaElement(XmlOut markup, XlsCell cell, XlsCellFormula formula)
        {
            var tokens = formula.Parsed.Tokens;
            if (tokens.Length >= 5 && tokens[0] == 0x01)
            {
                var master = (Row: tokens[1] | tokens[2] << 8, Column: tokens[3] | tokens[4] << 8);
                foreach (var array in sheet.ArrayFormulas)
                {
                    if (array.Row1 != master.Row || array.Column1 != master.Column || !Within(array, cell))
                        continue;
                    if (cell.Row != array.Row1 || cell.Column != array.Column1)
                        return;
                    var text = owner.decoder.Text(array.Parsed, FormulaPlace.Cell, index, cell.Row, cell.Column);
                    if (text == null)
                        return;
                    var attributes = " t=\"array\" ref=\"" + Range(array.Row1, array.Column1, array.Row2, array.Column2) + "\"";
                    if (array.AlwaysCalc)
                        attributes += " aca=\"1\"";
                    Formula(markup, attributes, text);
                    return;
                }
                foreach (var shared in sheet.SharedFormulas)
                {
                    if (shared.Row1 != master.Row || shared.Column1 != master.Column || !Within(shared, cell))
                        continue;
                    var text = owner.decoder.Text(shared.Parsed, FormulaPlace.Shared, index, cell.Row, cell.Column);
                    if (text != null)
                        Formula(markup, "", text);
                    return;
                }
                // A shared formula whose anchor is not where the token says: the first that holds the cell.
                foreach (var shared in sheet.SharedFormulas)
                {
                    if (!Within(shared, cell))
                        continue;
                    var text = owner.decoder.Text(shared.Parsed, FormulaPlace.Shared, index, cell.Row, cell.Column);
                    if (text != null)
                        Formula(markup, "", text);
                    return;
                }
                return;
            }
            if (tokens.Length >= 5 && tokens[0] == 0x02)
            {
                var master = (Row: tokens[1] | tokens[2] << 8, Column: tokens[3] | tokens[4] << 8);
                foreach (var table in sheet.Tables)
                {
                    if (table.Row1 != master.Row || table.Column1 != master.Column || !Within(table, cell))
                        continue;
                    if (cell.Row != table.Row1 || cell.Column != table.Column1)
                        return;
                    markup.Raw("<f t=\"dataTable\" ref=\"").Raw(Range(table.Row1, table.Column1, table.Row2, table.Column2)).Raw("\"");
                    if (table.TwoInputs)
                        markup.Raw(" dt2D=\"1\"");
                    if (table.RowInput && !table.TwoInputs)
                        markup.Raw(" dtr=\"1\"");
                    if (table.Deleted1)
                        markup.Raw(" del1=\"1\"");
                    if (table.Deleted2)
                        markup.Raw(" del2=\"1\"");
                    markup.Attribute("r1", A1(Math.Min(table.RowInputRow, 65535), Math.Min(table.RowInputColumn, 16383)));
                    if (table.TwoInputs)
                        markup.Attribute("r2", A1(Math.Min(table.ColumnInputRow, 65535), Math.Min(table.ColumnInputColumn, 16383)));
                    if (table.AlwaysCalc)
                        markup.Raw(" ca=\"1\"");
                    markup.Raw("/>");
                    return;
                }
                return;
            }
            var own = owner.decoder.Text(formula.Parsed, FormulaPlace.Cell, index, cell.Row, cell.Column);
            if (own != null)
                Formula(markup, "", own);
        }

        /// <summary>A formula element; one that begins or ends with blanks keeps them as Excel writes it.</summary>
        static void Formula(XmlOut markup, string attributes, string text)
        {
            markup.Raw("<f").Raw(attributes);
            if (Spaced(text))
                markup.Raw(" xml:space=\"preserve\"");
            markup.Raw(">").Text(text).Raw("</f>");
        }

        static bool Within(XlsRangeFormula range, XlsCell cell) =>
            cell.Row >= range.Row1 && cell.Row <= range.Row2 && cell.Column >= range.Column1 && cell.Column <= range.Column2;

        void Protection(XmlOut markup)
        {
            // What a protected sheet would allow is told of one that is not protected as well, unless it is the usual: to
            // select cells (measured).
            const int Selects = 1 << 10 | 1 << 14, Objects = 1 << 0 | 1 << 1;
            if (!sheet.Protected && (sheet.ProtectionOptions is not { Length: 4 } bytes || ((bytes[0] | bytes[1] << 8) & ~Objects) == Selects))
                return;
            markup.Raw("<sheetProtection");
            if (sheet.PasswordHash != 0)
                markup.Attribute("password", sheet.PasswordHash.ToString("X4", CultureInfo.InvariantCulture));
            if (sheet.Protected)
                markup.Raw(" sheet=\"1\"");
            if (sheet.ObjectsProtected)
                markup.Raw(" objects=\"1\"");
            if (sheet.ScenariosProtected)
                markup.Raw(" scenarios=\"1\"");
            if (sheet.ProtectionOptions is { Length: 4 } options)
            {
                // What a protected sheet still allows ([MS-XLS] 2.5.96 EnhancedProtection): a bit set allows it.
                var bits = options[0] | options[1] << 8;
                string[] names = ["", "", "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "", "sort", "autoFilter", "pivotTables", ""];
                for (var bit = 2; bit < names.Length; bit++)
                {
                    if (names[bit].Length > 0 && (bits & 1 << bit) != 0)
                        markup.Raw(" ").Raw(names[bit]).Raw("=\"0\"");
                }
                if ((bits & 1 << 10) == 0)
                    markup.Raw(" selectLockedCells=\"1\"");
                if ((bits & 1 << 14) == 0)
                    markup.Raw(" selectUnlockedCells=\"1\"");
            }
            markup.Raw("/>");
        }

        void Merged(XmlOut markup)
        {
            if (sheet.Merged.Count == 0)
                return;
            markup.Raw("<mergeCells count=\"").Number(sheet.Merged.Count).Raw("\">");
            foreach (var (row1, column1, row2, column2) in sheet.Merged)
                markup.Raw("<mergeCell ref=\"").Raw(Range(row1, column1, row2, column2)).Raw("\"/>");
            markup.Raw("</mergeCells>");
        }

        static readonly string[] ValidationTypes = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
        static readonly string[] Operators = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

        void Validations(XmlOut markup)
        {
            var valid = sheet.Validations.Where(v => v.Ranges.Count > 0).ToList();
            if (valid.Count == 0)
                return;
            markup.Raw("<dataValidations count=\"").Number(valid.Count).Raw("\"");
            if ((sheet.ValidationFlags & 0x0001) != 0)
                markup.Raw(" disablePrompts=\"1\"");
            markup.Raw(">");
            foreach (var validation in valid)
            {
                var flags = validation.Flags;
                var type = (int)(flags & 0x0F);
                var errorStyle = (int)(flags >> 4) & 7;
                var literal = (flags & 0x80) != 0;
                var op = (int)(flags >> 20) & 0x0F;
                markup.Raw("<dataValidation");
                if (type is > 0 and < 8)
                    markup.Attribute("type", ValidationTypes[type]);
                if (errorStyle == 1)
                    markup.Raw(" errorStyle=\"warning\"");
                else if (errorStyle == 2)
                    markup.Raw(" errorStyle=\"information\"");
                var ime = (int)(flags >> 10) & 0xFF;
                if (ime is > 0 and < 11)
                {
                    string[] modes = ["noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha", "fullHangul", "halfHangul"];
                    markup.Attribute("imeMode", modes[ime]);
                }
                if (op != 0 && type is > 0 and < 7 and not 3)
                    markup.Attribute("operator", op < Operators.Length ? Operators[op] : "between");
                if ((flags & 0x100) != 0)
                    markup.Raw(" allowBlank=\"1\"");
                if ((flags & 0x200) != 0)
                    markup.Raw(" showDropDown=\"1\"");
                if ((flags & 0x40000) != 0)
                    markup.Raw(" showInputMessage=\"1\"");
                if ((flags & 0x80000) != 0)
                    markup.Raw(" showErrorMessage=\"1\"");
                Message(markup, "errorTitle", validation.ErrorTitle);
                Message(markup, "error", validation.Error);
                Message(markup, "promptTitle", validation.PromptTitle);
                Message(markup, "prompt", validation.Prompt);
                // Whole columns stay whole in the larger sheets of today, here and nowhere else (measured).
                markup.Attribute("sqref", string.Join(" ", validation.Ranges.Select(r => r is { Row1: 0, Row2: 65535 }
                    ? A1(0, Math.Min(r.Column1, 255)) + ":" + A1(1048575, Math.Min(r.Column2, 255)) : Range(r.Row1, r.Column1, r.Row2, r.Column2))));
                markup.Raw(">");
                var (originRow, originColumn) = (validation.Ranges[0].Row1, validation.Ranges[0].Column1);
                if (validation.Formula1 != null)
                {
                    string? listed = null;
                    var text = literal ? owner.ListText(validation.Formula1, out listed) : owner.decoder.Text(validation.Formula1, FormulaPlace.Range, index, originRow, originColumn);
                    if (listed != null)
                    {
                        var (prefix, space) = DataValidation.ListSpace(listed);
                        markup.Raw($"<mc:AlternateContent xmlns:{prefix}=\"{space}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"{prefix}\"><{prefix}:list>")
                            .Text(listed).Raw($"</{prefix}:list></mc:Choice><mc:Fallback><formula1>").Text(text!).Raw("</formula1></mc:Fallback></mc:AlternateContent>");
                    }
                    else if (text != null)
                        markup.Raw("<formula1>").Text(text).Raw("</formula1>");
                }
                if (validation.Formula2 != null && type is not 3 and not 7)
                {
                    var text = owner.decoder.Text(validation.Formula2, FormulaPlace.Range, index, originRow, originColumn);
                    if (text != null)
                        markup.Raw("<formula2>").Text(text).Raw("</formula2>");
                }
                markup.Raw("</dataValidation>");
            }
            markup.Raw("</dataValidations>");
        }

        /// <summary>A text shown with a validation; its line breaks are written in words (measured).</summary>
        static void Message(XmlOut markup, string attribute, string text)
        {
            if (text.Length > 0)
                markup.Raw(" ").Raw(attribute).Raw("=\"").Raw(XmlOut.Escape(Strings.XString.Encode(text).Replace("\n", "_x000a_", StringComparison.Ordinal), attribute: true)).Raw("\"");
        }

        void Hyperlinks(XmlOut markup)
        {
            if (sheet.Hyperlinks.Count == 0)
                return;
            markup.Raw("<hyperlinks>");
            foreach (var link in sheet.Hyperlinks)
            {
                markup.Raw("<hyperlink ref=\"").Raw(Range(link.Row1, link.Column1, link.Row2, link.Column2)).Raw("\"");
                if (link.Target is { Length: > 0 } target)
                    markup.Attribute("r:id", Relationship(OfficeRelationships + "/hyperlink", target, external: true));
                if (link.Location is { Length: > 0 } location)
                    markup.Attribute("location", location);
                if (link.Tooltip is { Length: > 0 } tooltip)
                    markup.Attribute("tooltip", tooltip);
                // What the cell itself says is not said again of a link out of the workbook (measured: 449 links; texts beyond
                // 255 characters, links of several cells and links to a place in the workbook always say it).
                // A link without a text of its own says its target (measured).
                if ((link.Display ?? (link.Target is { Length: > 0 } ? link.Target : link.Location)) is { Length: > 0 } display
                    && !(link.Target is { Length: > 0 } && display.Length <= 255 && (link.Row1, link.Column1) == (link.Row2, link.Column2) && display == TextAt(link.Row1, link.Column1)))
                    markup.Attribute("display", display);
                markup.Raw("/>");
            }
            markup.Raw("</hyperlinks>");
        }

        Dictionary<(int Row, int Column), string>? texts;

        /// <summary>The text of a cell; null of one that has none.</summary>
        string? TextAt(int row, int column)
        {
            if (texts == null)
            {
                texts = [];
                foreach (var cell in sheet.Cells)
                {
                    if (cell.Formula is { ValueKind: 1, Text: { } result })
                        texts[(cell.Row, cell.Column)] = result;
                    else if (cell.Formula == null && cell.Kind == XlsValue.Text)
                        texts[(cell.Row, cell.Column)] = cell.Index < 0 ? cell.Text ?? "" : cell.Index < owner.book.Strings.Count ? owner.book.Strings[cell.Index].Text : "";
                }
            }
            return texts.GetValueOrDefault((row, column));
        }

        void Printing(XmlOut markup)
        {
            if (sheet.PrintHeadings || sheet.PrintGridlines || sheet.HCenter || sheet.VCenter)
            {
                markup.Raw("<printOptions");
                if (sheet.HCenter)
                    markup.Raw(" horizontalCentered=\"1\"");
                if (sheet.VCenter)
                    markup.Raw(" verticalCentered=\"1\"");
                if (sheet.PrintHeadings)
                    markup.Raw(" headings=\"1\"");
                if (sheet.PrintGridlines)
                    markup.Raw(" gridLines=\"1\"");
                if (sheet.PrintGridlines && !sheet.GridSet)
                    markup.Raw(" gridLinesSet=\"0\"");
                markup.Raw("/>");
            }
            var (header, footer) = (0.5, 0.5);
            var setup = sheet.Setup;
            if (setup is { Length: >= 34 })
            {
                header = BitConverter.ToDouble(setup, 16);
                footer = BitConverter.ToDouble(setup, 24);
            }
            markup.Raw("<pageMargins");
            markup.Attribute("left", sheet.LeftMargin ?? 0.75);
            markup.Attribute("right", sheet.RightMargin ?? 0.75);
            markup.Attribute("top", sheet.TopMargin ?? 1);
            markup.Attribute("bottom", sheet.BottomMargin ?? 1);
            markup.Attribute("header", header);
            markup.Attribute("footer", footer);
            markup.Raw("/>");
            if (setup is { Length: >= 34 })
                PageSetup(markup, setup);
            HeaderFooter(markup);
            Breaks(markup, "rowBreaks", sheet.RowBreaks, 16383);
            Breaks(markup, "colBreaks", sheet.ColumnBreaks, 1048575);
        }

        /// <summary>
        /// The page setup of the SETUP record, the attributes at their schema's defaults left out as Excel leaves them;
        /// what a printer gives (paper, scale, orientation, resolution, copies) only where the record says it has it,
        /// with the printer's settings (the PLS record) as a part of their own. Without a printer's settings Excel writes
        /// nothing where the rest is as usual, else zeros for them (measured).
        /// </summary>
        void PageSetup(XmlOut markup, byte[] setup)
        {
            int U16(int at) => setup[at] | setup[at + 1] << 8;
            var paper = U16(0);
            var scale = U16(2);
            var start = (short)U16(4);
            var fitWidth = U16(6);
            var fitHeight = U16(8);
            var flags = U16(10);
            var resolution = (uint)(short)U16(12);
            var verticalResolution = (uint)(short)U16(14);
            var copies = U16(32);
            var noPrinter = (flags & 0x04) != 0;
            if (noPrinter)
            {
                if (start == 1 && fitWidth == 1 && fitHeight == 1 && (flags & 0x0EB9) == 0)
                    return;
                (paper, scale, resolution, verticalResolution, copies) = (0, 0, 0, 0, 0);
            }
            var attributes = new XmlOut();
            if (paper != 1)
                attributes.Attribute("paperSize", paper);
            if (scale != 100)
                attributes.Attribute("scale", scale);
            // The number is written whether it is used or not (measured); a negative one as four bytes without a sign.
            if (start != 1)
                attributes.Attribute("firstPageNumber", (uint)start);
            if (fitWidth != 1)
                attributes.Attribute("fitToWidth", fitWidth);
            if (fitHeight != 1)
                attributes.Attribute("fitToHeight", fitHeight);
            if ((flags & 0x01) != 0)
                attributes.Raw(" pageOrder=\"overThenDown\"");
            if (noPrinter || (flags & 0x40) == 0)
                attributes.Raw(noPrinter || (flags & 0x02) != 0 ? " orientation=\"portrait\"" : " orientation=\"landscape\"");
            if (noPrinter)
                attributes.Raw(" usePrinterDefaults=\"0\"");
            if ((flags & 0x08) != 0)
                attributes.Raw(" blackAndWhite=\"1\"");
            if ((flags & 0x10) != 0)
                attributes.Raw(" draft=\"1\"");
            if ((flags & 0x20) != 0)
                attributes.Raw((flags & 0x200) != 0 ? " cellComments=\"atEnd\"" : " cellComments=\"asDisplayed\"");
            if ((flags & 0x80) != 0)
                attributes.Raw(" useFirstPageNumber=\"1\"");
            var errors = (flags >> 10) & 3;
            if (errors == 1)
                attributes.Raw(" errors=\"blank\"");
            else if (errors == 2)
                attributes.Raw(" errors=\"dash\"");
            else if (errors == 3)
                attributes.Raw(" errors=\"NA\"");
            if (resolution != 600)
                attributes.Raw(" horizontalDpi=\"").Raw(resolution.ToString(CultureInfo.InvariantCulture)).Raw("\"");
            if (verticalResolution != 600)
                attributes.Raw(" verticalDpi=\"").Raw(verticalResolution.ToString(CultureInfo.InvariantCulture)).Raw("\"");
            if (copies != 1)
                attributes.Attribute("copies", copies);
            if (!noPrinter && !loose && sheet.PrinterSettings is { Length: > 0 } settings)
            {
                var part = owner.PrinterSettings(settings);
                attributes.Attribute("r:id", Relationship(OfficeRelationships + "/printerSettings", "../printerSettings/" + part));
            }
            var text = Encoding.UTF8.GetString(attributes.ToArray());
            if (text.Length > 0)
                markup.Raw("<pageSetup").Raw(text).Raw("/>");
        }

        /// <summary>
        /// The headers and footers: those of the HEADER and FOOTER records, and the HEADERFOOTER record's (the pages
        /// that differ, the first and the even ones, and whether they scale with the document and keep to the margins).
        /// Without that record, as in every file older than Excel 2007, they do not keep to the margins (measured).
        /// </summary>
        void HeaderFooter(XmlOut markup)
        {
            int flags = 0x04;
            string? evenHeader = null, evenFooter = null, firstHeader = null, firstFooter = null;
            if (sheet.HeaderFooter is { Length: >= 38 } data && data.AsSpan(12, 16).IndexOfAnyExcept((byte)0) < 0)
            {
                flags = data[28] | data[29] << 8;
                var record = BiffRecord.Over(data, 30, data.Length - 30);
                try
                {
                    var counts = new[] { record.U16(), record.U16(), record.U16(), record.U16() };
                    var texts = new string?[4];
                    for (var i = 0; i < 4; i++)
                        texts[i] = counts[i] > 0 ? record.XLUnicodeString() : null;
                    (evenHeader, evenFooter, firstHeader, firstFooter) = (texts[0], texts[1], texts[2], texts[3]);
                }
                catch (InvalidDataException)
                {
                }
            }
            var differentOddEven = (flags & 1) != 0;
            var differentFirst = (flags & 2) != 0;
            var hasText = sheet.Header is { Length: > 0 } || sheet.Footer is { Length: > 0 } || evenHeader != null || evenFooter != null || firstHeader != null || firstFooter != null;
            // A sheet without any record of its page's setup has no element for them.
            if (!hasText && ((flags & 0x0F) == 0x0C || sheet.Header == null && sheet.Footer == null && sheet.Setup == null))
                return;
            markup.Raw("<headerFooter");
            if (differentOddEven)
                markup.Raw(" differentOddEven=\"1\"");
            if (differentFirst)
                markup.Raw(" differentFirst=\"1\"");
            if ((flags & 4) == 0)
                markup.Raw(" scaleWithDoc=\"0\"");
            if ((flags & 8) == 0)
                markup.Raw(" alignWithMargins=\"0\"");
            markup.Raw(">");
            void Text(string element, string? text)
            {
                if (text is not { Length: > 0 })
                    return;
                text = text.Replace("\r\n", "\n").Replace('\r', '\n');
                var space = char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) ? " xml:space=\"preserve\"" : "";
                markup.Raw("<").Raw(element).Raw(space).Raw(">").Text(XString.Encode(text)).Raw("</").Raw(element).Raw(">");
            }
            Text("oddHeader", sheet.Header);
            Text("oddFooter", sheet.Footer);
            // Those of other pages are written whether they are used or not (measured).
            Text("evenHeader", evenHeader);
            Text("evenFooter", evenFooter);
            Text("firstHeader", firstHeader);
            Text("firstFooter", firstFooter);
            markup.Raw("</headerFooter>");
        }

        /// <summary>The breaks between pages, each with the columns or rows it goes through; one through all goes through all of today's.</summary>
        static void Breaks(XmlOut markup, string element, List<(int At, int First, int Last)> breaks, int max)
        {
            if (breaks.Count == 0)
                return;
            markup.Raw("<").Raw(element).Raw(" count=\"").Number(breaks.Count).Raw("\" manualBreakCount=\"").Number(breaks.Count).Raw("\">");
            foreach (var (at, first, last) in breaks)
            {
                markup.Raw("<brk id=\"").Number(at).Raw("\"");
                if (first != 0)
                    markup.Raw(" min=\"").Number(first).Raw("\"");
                if (last != 0)
                    markup.Raw(" max=\"").Number(last == (max + 1) / 64 - 1 || last == (max + 1) / 16 - 1 ? max : last).Raw("\"");
                markup.Raw(" man=\"1\"/>");
            }
            markup.Raw("</").Raw(element).Raw(">");
        }

        // --------------------------------------------------------------------------------------------------------
        // Notes

        /// <summary>Writes the part of the sheet's notes, and the relationships to it, the drawings and the hyperlinks' targets.</summary>
        public void WriteRelated(int number)
        {
            if (sheet.Notes.Count > 0)
            {
                var texts = new Dictionary<int, (string Text, (int At, int Font)[]? Runs)>();
                foreach (var box in sheet.Drawing.Texts)
                {
                    if (box.Owner is { } o)
                        texts.TryAdd(o.Id, (box.Text, box.Runs));
                }
                var authors = new List<string>();
                var comments = new XmlOut();
                comments.Raw(XmlOut.Declaration).Raw("<comments xmlns=\"").Raw(Main).Raw("\"><authors>");
                foreach (var note in sheet.Notes)
                {
                    if (!authors.Contains(note.Author))
                        authors.Add(note.Author);
                }
                foreach (var author in authors)
                    comments.Raw("<author>").Text(XString.Encode(author)).Raw("</author>");
                comments.Raw("</authors><commentList>");
                foreach (var note in sheet.Notes)
                {
                    texts.TryGetValue(note.ObjectId, out var text);
                    if (note.Own)
                        text = (note.Text, null);
                    comments.Raw("<comment ref=\"").Raw(A1(Math.Min(note.Row, 65535), Math.Min(note.Column, 255))).Raw("\" authorId=\"")
                        .Number(authors.IndexOf(note.Author)).Raw("\"><text>");
                    owner.RichText(comments, text.Text ?? "", text.Runs);
                    comments.Raw("</text></comment>");
                }
                comments.Raw("</commentList></comments>");
                var commentsPart = $"xl/comments{number}.xml";
                owner.Entry(commentsPart, comments.ToArray());
                owner.Override("/" + commentsPart, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
                Relationship(OfficeRelationships + "/comments", $"../comments{number}.xml");
            }
            if (relationships.Length > 0)
                owner.Entry("xl/" + relationshipsPart, XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships + "\">" + relationships + "</Relationships>");
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Conditional formats and validations

    static readonly string[] CompareOperators = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

    /// <summary>A rule of a conditional format: a comparison with the cell's value or a formula, its formats among the DXFs.</summary>
    /// <summary>The items of a list a validation gives in place: its text with the items separated by zeros, as Excel writes it ("a,b,c").</summary>
    /// <param name="listed">The items as newer files have them where one holds a comma of its own.</param>
    string? ListText(XlsFormula formula, out string? listed)
    {
        listed = null;
        var tokens = formula.Tokens;
        if (tokens.Length < 3 || tokens[0] != 0x17)
            return decoder.Text(formula, FormulaPlace.Range, 0, 0, 0);
        var count = tokens[1];
        var wide = (tokens[2] & 1) != 0;
        var length = wide ? count * 2 : count;
        if (3 + length > tokens.Length)
            return null;
        var text = wide ? Encoding.Unicode.GetString(tokens, 3, length) : Encoding.Latin1.GetString(tokens, 3, length);
        if (text.Contains('\0') && text.Contains(','))
            listed = DataValidation.List(text.Split('\0')).Listed;
        return "\"" + text.Replace('\0', ',').Replace("\"", "\"\"") + "\"";
    }
}
