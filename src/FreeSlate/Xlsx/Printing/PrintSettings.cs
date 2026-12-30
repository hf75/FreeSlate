using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// What a worksheet says about how it prints (catalog: sheet.pageSetup): its paper, orientation and scale, its margins,
/// whether gridlines and headings print, its headers and footers, the page breaks set by hand, and the print area and
/// titles its defined names give. What the file leaves out is what a new sheet of Excel has.
/// </summary>
sealed class PrintSettings
{
    /// <summary>The paper's number as Excel numbers paper sizes (9 is A4, 1 is Letter); 0 where the sheet names none.</summary>
    public int PaperSize;

    /// <summary>
    /// Whether the sheet says how it prints and names no paper there: Excel leaves out the number of Letter, and takes that for it, but not where the
    /// printer's own settings are not to count (usePrinterDefaults; measured, also with chart sheets).
    /// </summary>
    public bool PaperLeftOut;

    /// <summary>The paper's size in millimetres where the sheet gives it as such (paperWidth, paperHeight), else null.</summary>
    public (double Width, double Height)? PaperMillimetres;

    public bool Landscape;

    /// <summary>The scale in percent the sheet prints at, where it is not fitted to pages.</summary>
    public int Scale = 100;

    /// <summary>Whether the sheet is fitted to so many pages across and down (0: as many as the other direction needs).</summary>
    public bool FitToPage;

    public int FitWidth = 1, FitHeight = 1;

    /// <summary>The points on an inch the printer is asked for.</summary>
    public int HorizontalDpi = 600, VerticalDpi = 600;

    /// <summary>Whether pages are numbered across first, then down; else down first, then across.</summary>
    public bool OverThenDown;

    /// <summary>The first page's number where the sheet sets one.</summary>
    public int? FirstPageNumber;

    public bool BlackAndWhite, Draft;

    /// <summary>How cell errors print: displayed, blank, dash or NA.</summary>
    public string Errors = "displayed";

    /// <summary>How the notes of cells print.</summary>
    public PrintedNotes Notes;

    /// <summary>The margins in inches.</summary>
    public double Left = 0.7, Right = 0.7, Top = 0.75, Bottom = 0.75, Header = 0.3, Footer = 0.3;

    public bool CenterHorizontally, CenterVertically, Headings, Gridlines;

    /// <summary>The headers and footers; null where the sheet has none.</summary>
    public HeaderFooterTexts? HeaderFooter;

    /// <summary>The rows and columns that begin a page by hand (their indexes from 0), in order.</summary>
    public List<int> RowBreaks = [], ColumnBreaks = [];

    /// <summary>The print area's rectangles; empty where the sheet prints what it holds.</summary>
    public List<RangeRef> Areas = [];

    /// <summary>The rows and the columns that print on every page (print titles), from 0.</summary>
    public (int First, int Last)? TitleRows, TitleColumns;

    /// <summary>The relationship of the drawing that holds the pictures of the headers and footers (legacyDrawingHF), if any.</summary>
    public string? HeaderFooterPictures;

    /// <summary>Whether the settings are a chart sheet's, which prints across the paper where it names no orientation (d-charts' C2).</summary>
    bool chart;

    /// <summary>Reads a sheet's print settings from the markup kept beside its cells and from the workbook's names.</summary>
    public static PrintSettings Read(Worksheet sheet)
    {
        var settings = new PrintSettings();
        settings.Top = settings.Bottom = sheet.Workbook.Culture.Words.PageMargin;
        if (sheet.Kind == SheetKind.Chart)
        {
            (settings.chart, settings.Landscape) = (true, true);
            settings.ReadPart(sheet);
            return settings;
        }
        sheet.Load();
        foreach (var section in sheet.Sections)
        {
            if (section.Markup == null || section.Name is not ("sheetPr" or "sheetFormatPr" or "printOptions" or "pageMargins" or "pageSetup"
                or "headerFooter" or "rowBreaks" or "colBreaks" or "legacyDrawingHF"))
                continue;
            try
            {
                using var reader = XmlReader.Create(new StringReader(section.Markup), XmlOut.Fragment);
                settings.Read(reader, section.Name);
            }
            catch (XmlException)
            {
            }
        }
        settings.RowBreaks.Sort();
        settings.ColumnBreaks.Sort();
        foreach (var name in sheet.Workbook.Names)
        {
            if (name.Sheet != sheet)
                continue;
            if (name.Name.Equals("_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase))
                settings.Areas = Ranges(name.Text);
            else if (name.Name.Equals("_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var range in Ranges(name.Text))
                {
                    if (range.IsWholeRows)
                        settings.TitleRows = (range.Row, range.LastRow);
                    else if (range.IsWholeColumns)
                        settings.TitleColumns = (range.Column, range.LastColumn);
                }
            }
        }
        return settings;
    }

    /// <summary>The settings of a sheet whose part is not read with cells (a chart sheet's), from the part itself.</summary>
    void ReadPart(Worksheet sheet)
    {
        if (sheet.Part is not { } part || !sheet.Workbook.Package.Exists(part))
            return;
        try
        {
            foreach (var element in sheet.Workbook.Package.ReadXml(part).Root?.Elements() ?? [])
            {
                if (element.Name.LocalName is not ("pageMargins" or "pageSetup" or "headerFooter" or "legacyDrawingHF"))
                    continue;
                using var reader = element.CreateReader();
                Read(reader, element.Name.LocalName);
            }
        }
        catch (XmlException)
        {
        }
    }

    void Read(XmlReader reader, string section)
    {
        HeaderFooterTexts? texts = section == "headerFooter" ? new HeaderFooterTexts() : null;
        // Reading an element's text moves to the node after it, which is not to be skipped.
        var advanced = false;
        while (advanced || reader.Read())
        {
            advanced = false;
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            switch (reader.LocalName)
            {
                case "pageSetUpPr":
                    FitToPage = Flag(reader.GetAttribute("fitToPage"));
                    break;
                case "printOptions":
                    CenterHorizontally = Flag(reader.GetAttribute("horizontalCentered"));
                    CenterVertically = Flag(reader.GetAttribute("verticalCentered"));
                    Headings = Flag(reader.GetAttribute("headings"));
                    Gridlines = Flag(reader.GetAttribute("gridLines"));
                    break;
                case "pageMargins":
                    Left = Number(reader.GetAttribute("left")) ?? Left;
                    Right = Number(reader.GetAttribute("right")) ?? Right;
                    Top = Number(reader.GetAttribute("top")) ?? Top;
                    Bottom = Number(reader.GetAttribute("bottom")) ?? Bottom;
                    Header = Number(reader.GetAttribute("header")) ?? Header;
                    Footer = Number(reader.GetAttribute("footer")) ?? Footer;
                    break;
                case "pageSetup":
                    PaperSize = (int)(Number(reader.GetAttribute("paperSize")) ?? 0);
                    if (Length(reader.GetAttribute("paperWidth")) is { } width && Length(reader.GetAttribute("paperHeight")) is { } height)
                        PaperMillimetres = (width, height);
                    PaperLeftOut = PaperMillimetres == null && reader.GetAttribute("paperSize") == null && Flag(reader.GetAttribute("usePrinterDefaults"), true);
                    Landscape = reader.GetAttribute("orientation") switch
                    {
                        "landscape" => true,
                        "portrait" => false,
                        _ => chart,
                    };
                    // A scale of 0, as files of other programs have, prints like 100 (measured: sheets of 11 points).
                    Scale = (int)(Number(reader.GetAttribute("scale")) ?? 100) is var scale and not 0 ? Math.Clamp(scale, 10, 400) : 100;
                    FitWidth = Math.Max(0, (int)(Number(reader.GetAttribute("fitToWidth")) ?? 1));
                    FitHeight = Math.Max(0, (int)(Number(reader.GetAttribute("fitToHeight")) ?? 1));
                    HorizontalDpi = (int)Math.Clamp(Number(reader.GetAttribute("horizontalDpi")) ?? 600, 0, int.MaxValue);
                    VerticalDpi = (int)Math.Clamp(Number(reader.GetAttribute("verticalDpi")) ?? 600, 0, int.MaxValue);
                    OverThenDown = reader.GetAttribute("pageOrder") == "overThenDown";
                    // One that is asked for and not said is 1, as the schema has it and Excel writes it into an OpenDocument file.
                    if (Flag(reader.GetAttribute("useFirstPageNumber")))
                        FirstPageNumber = (int)(Number(reader.GetAttribute("firstPageNumber")) ?? 1);
                    BlackAndWhite = Flag(reader.GetAttribute("blackAndWhite"));
                    Draft = Flag(reader.GetAttribute("draft"));
                    Errors = reader.GetAttribute("errors") ?? Errors;
                    Notes = (PrintedNotes)Math.Max(0, Array.IndexOf(PageSetup.NoteNames, reader.GetAttribute("cellComments")));
                    break;
                case "headerFooter" when texts != null:
                    texts.DifferentOddEven = Flag(reader.GetAttribute("differentOddEven"));
                    texts.DifferentFirst = Flag(reader.GetAttribute("differentFirst"));
                    texts.ScaleWithDocument = reader.GetAttribute("scaleWithDoc") is not ("0" or "false");
                    texts.AlignWithMargins = reader.GetAttribute("alignWithMargins") is not ("0" or "false");
                    break;
                case "oddHeader" or "oddFooter" or "evenHeader" or "evenFooter" or "firstHeader" or "firstFooter" when texts != null:
                    var name = reader.LocalName;
                    var text = reader.ReadElementContentAsString();
                    advanced = true;
                    switch (name)
                    {
                        case "oddHeader": texts.OddHeader = text; break;
                        case "oddFooter": texts.OddFooter = text; break;
                        case "evenHeader": texts.EvenHeader = text; break;
                        case "evenFooter": texts.EvenFooter = text; break;
                        case "firstHeader": texts.FirstHeader = text; break;
                        case "firstFooter": texts.FirstFooter = text; break;
                    }
                    break;
                case "legacyDrawingHF":
                    HeaderFooterPictures = reader.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                    break;
                case "brk":
                    if (Number(reader.GetAttribute("id")) is { } id and > 0 && Flag(reader.GetAttribute("man"), fallback: false))
                        (section == "rowBreaks" ? RowBreaks : ColumnBreaks).Add((int)id);
                    break;
            }
        }
        if (texts != null)
            HeaderFooter = texts;
    }

    static bool Flag(string? text, bool fallback = false) => text == null ? fallback : text is "1" or "true" or "on";

    static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>A length the paper is given in ("210mm", "8.5in", "21cm"), in millimetres.</summary>
    static double? Length(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return null;
        var (unit, factor) = text.EndsWith("mm", StringComparison.Ordinal) ? (2, 1.0) : text.EndsWith("cm", StringComparison.Ordinal) ? (2, 10.0)
            : text.EndsWith("in", StringComparison.Ordinal) ? (2, 25.4) : text.EndsWith("pt", StringComparison.Ordinal) ? (2, 25.4 / 72)
            : text.EndsWith("pc", StringComparison.Ordinal) ? (2, 25.4 / 6) : (0, 1.0);
        return Number(text[..^unit]) is { } value and > 0 ? value * factor : null;
    }

    /// <summary>The rectangles a print area or print titles name ("Sheet1!$A$1:$D$9,Sheet1!$1:$2"), without the sheets' names.</summary>
    static List<RangeRef> Ranges(string text)
    {
        var ranges = new List<RangeRef>();
        var quoted = false;
        var start = 0;
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] == '\'')
                quoted = !quoted;
            if (i < text.Length && (quoted || text[i] != ','))
                continue;
            var part = text[start..i].Trim();
            start = i + 1;
            var bang = part.LastIndexOf('!');
            if (bang >= 0)
                part = part[(bang + 1)..];
            if (RangeRef.TryParse(part, out var range))
                ranges.Add(range);
        }
        return ranges;
    }
}

/// <summary>The texts of a sheet's headers and footers in Excel's notation (&amp;L, &amp;C, &amp;R sections, &amp;P for the page's number).</summary>
sealed class HeaderFooterTexts
{
    public string? OddHeader, OddFooter, EvenHeader, EvenFooter, FirstHeader, FirstFooter;
    public bool DifferentOddEven, DifferentFirst;
    public bool ScaleWithDocument = true, AlignWithMargins = true;

    /// <summary>
    /// The header and footer of a page and the suffix of their pictures' names ("FIRST", "EVEN" or none): the first
    /// page's of a sheet's first page, the even pages' of a page whose number is even (h-pictures' O1, whose pages
    /// begin at 2).
    /// </summary>
    /// <param name="index">The page among the pages of its sheet, from 1.</param>
    /// <param name="number">The number the page prints as.</param>
    public (string? Header, string? Footer, string Kind) Of(int index, int number)
    {
        if (DifferentFirst && index == 1)
            return (FirstHeader, FirstFooter, "FIRST");
        if (DifferentOddEven && number % 2 == 0)
            return (EvenHeader, EvenFooter, "EVEN");
        return (OddHeader, OddFooter, "");
    }
}
