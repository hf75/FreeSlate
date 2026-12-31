using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

public enum PageOrientation
{
    Portrait,
    Landscape,
}

/// <summary>How the notes of cells print.</summary>
public enum PrintedNotes
{
    None,
    /// <summary>On pages of their own after the sheet.</summary>
    AtEnd,
    /// <summary>Those the sheet shows, where it shows them.</summary>
    AsDisplayed,
}

/// <summary>How cells with errors print.</summary>
public enum PrintedErrors
{
    Displayed,
    Blank,
    Dash,
    /// <summary>All as #N/A.</summary>
    NotAvailable,
}

/// <summary>The margins of a page in inches; headers and footers stand at their own distance from the paper's edges.</summary>
public readonly record struct PageMargins(double Left, double Right, double Top, double Bottom, double Header, double Footer)
{
    /// <summary>The margins of a new sheet.</summary>
    public static PageMargins Normal => new(0.7, 0.7, 0.75, 0.75, 0.3, 0.3);
}

/// <summary>How many pages a sheet is made to fit on; 0 for as many as the other direction needs.</summary>
public readonly record struct PageFit(int Wide, int High);

/// <summary>The points a printer is asked for on an inch of paper, across and down.</summary>
public readonly record struct PageQuality(int Across, int Down);

/// <summary>
/// The three parts of a header or footer, in Excel's codes: &amp;P the page's number, &amp;N how many pages there are,
/// &amp;D the date, &amp;T the time, &amp;F the file, &amp;Z its folder, &amp;A the sheet, &amp;B bold, &amp;I italic,
/// &amp;U underlined, &amp;14 a size, &amp;"Arial,Bold" a font, &amp;K0563C1 a color, &amp;&amp; an ampersand.
/// </summary>
public sealed partial record PageText(string Left = "", string Center = "", string Right = "")
{
    /// <summary>The text as files write it, "&amp;LLeft&amp;CCenter&amp;RRight"; empty where nothing is said.</summary>
    public override string ToString() => (Left.Length > 0 ? "&L" + Left : "") + (Center.Length > 0 ? "&C" + Center : "") + (Right.Length > 0 ? "&R" + Right : "");

    /// <summary>Reads a text as files write it; what stands before the first part is in the middle.</summary>
    public static PageText Parse(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        string[] parts = ["", "", ""];
        var (part, start) = (1, 0);
        for (var i = 0; i + 1 < text.Length; i++)
        {
            if (text[i] != '&')
                continue;
            if (text[i + 1] == '"')
            {
                // The name of a font stands in quotes.
                i = text.IndexOf('"', i + 2) is >= 0 and var end ? end : text.Length;
                continue;
            }
            if ("LCR".IndexOf(char.ToUpperInvariant(text[i + 1])) is >= 0 and var next)
            {
                parts[part] += text[start..i];
                (part, start) = (next, i + 2);
            }
            i++;
        }
        parts[part] += text[start..];
        return new PageText(parts[0], parts[1], parts[2]);
    }
}

/// <summary>How a sheet prints: its paper, scale and margins, headers and footers.</summary>
public sealed record PageSetup
{
    public PageOrientation Orientation { get; init; }

    /// <summary>The paper by the number Windows gives it: 1 Letter, 5 Legal, 8 A3, 9 A4, 11 A5; 0 for the printer's own.</summary>
    public int PaperSize { get; init; }

    /// <summary>The scale in percent, 10 to 400; not used where the sheet is made to fit pages.</summary>
    public int Scale { get; init; } = 100;

    /// <summary>The pages the sheet is made to fit on; null to print it in its scale.</summary>
    public PageFit? Fit { get; init; }

    /// <summary>The pages kept beside the scale, which count again once the sheet is made to fit: one across and one down at first. Those of <see cref="Fit"/> go before them.</summary>
    public PageFit FitPages { get; init; } = new(1, 1);

    /// <summary>What the printer is asked for; files that say nothing mean 600.</summary>
    public PageQuality Quality { get; init; } = new(600, 600);

    public PageMargins Margins { get; init; } = PageMargins.Normal;
    public bool CenterHorizontally { get; init; }
    public bool CenterVertically { get; init; }
    public bool GridLines { get; init; }

    /// <summary>The letters of the columns and the numbers of the rows.</summary>
    public bool Headings { get; init; }

    public bool BlackAndWhite { get; init; }

    /// <summary>Without pictures and lines, to save ink.</summary>
    public bool Draft { get; init; }

    /// <summary>Whether the pages go to the right first, then down.</summary>
    public bool OverThenDown { get; init; }

    /// <summary>The number of the first page; null to count on from the sheet before.</summary>
    public int? FirstPageNumber { get; init; }

    public PrintedNotes Notes { get; init; }
    public PrintedErrors Errors { get; init; }
    public PageText Header { get; init; } = new();
    public PageText Footer { get; init; } = new();

    /// <summary>Whether pages with even numbers have the headers and footers of their own.</summary>
    public bool DifferentEvenPages { get; init; }

    public PageText EvenHeader { get; init; } = new();
    public PageText EvenFooter { get; init; } = new();

    /// <summary>Whether the first page has the headers and footers of its own.</summary>
    public bool DifferentFirstPage { get; init; }

    public PageText FirstHeader { get; init; } = new();
    public PageText FirstFooter { get; init; } = new();

    /// <summary>Whether headers and footers are as large as the sheet's scale makes it.</summary>
    public bool HeadersScale { get; init; } = true;

    /// <summary>Whether headers and footers begin and end at the page's margins.</summary>
    public bool HeadersAlign { get; init; } = true;

    internal static readonly string[] NoteNames = ["none", "atEnd", "asDisplayed"];
    internal static readonly string[] ErrorNames = ["displayed", "blank", "dash", "NA"];

    internal void Check()
    {
        if (Scale is < 10 or > 400)
            throw new ArgumentOutOfRangeException(nameof(Scale), Scale, "The scale is 10 to 400 percent.");
        if ((Fit ?? FitPages) is var fit && (fit.Wide is < 0 or > 32767 || fit.High is < 0 or > 32767))
            throw new ArgumentOutOfRangeException(nameof(Fit), "A sheet fits on 0 to 32767 pages.");
        if (Margins is var m && !Array.TrueForAll([m.Left, m.Right, m.Top, m.Bottom, m.Header, m.Footer], size => size >= 0 && double.IsFinite(size)))
            throw new ArgumentOutOfRangeException(nameof(Margins), "A margin cannot be negative, nor without end.");
        foreach (var text in new[] { Header, Footer, EvenHeader, EvenFooter, FirstHeader, FirstFooter })
        {
            if (text.ToString().Length > 255)
                throw new ArgumentException("A header or footer has no more than 255 characters.");
        }
    }
}

// How the sheet prints: its page, print area and titles, and page breaks.
public sealed partial class Worksheet
{
    const string AreaName = "_xlnm.Print_Area";
    const string TitlesName = "_xlnm.Print_Titles";

    const string PrintingUri = "{3B1E7C64-0D5A-4C1B-8E0F-6D2A9C7B5F18}";
    static readonly XNamespace Own = "urn:freeslate:sheet";

    /// <summary>
    /// Whether the sheet prints with the workbook; asked for by its name it always does. Files of OpenDocument say so of their
    /// sheets, and .xlsx files of this engine keep it. Excel knows nothing of it: it prints every sheet that is visible, and leaves the
    /// word out of the files it saves; .xlsb and .xls have no place for it.
    /// </summary>
    public bool IsPrinted
    {
        get => (string?)SheetSections.Find(this, "extLst")?.Elements().Elements(Own + "printing").FirstOrDefault()?.Attribute("on") != "0";
        set
        {
            if (value == IsPrinted)
                return;
            if (Kind == SheetKind.Chart)
                Drawable();
            SheetSections.Change(this, "extLst", list =>
            {
                list.Elements().Where(e => e.Element(Own + "printing") != null).Remove();
                if (!value)
                {
                    list.Add(new XElement(list.Name.Namespace + "ext", new XAttribute("uri", PrintingUri), new XAttribute(XNamespace.Xmlns + "fs", Own.NamespaceName),
                        new XElement(Own + "printing", new XAttribute("on", "0"))));
                }
            });
        }
    }

    /// <summary>
    /// How the sheet prints: <c>sheet.PageSetup = sheet.PageSetup with { Orientation = PageOrientation.Landscape, Fit = new(1, 0) }</c>.
    /// A chart sheet keeps what is said of its paper, margins, headers and footers, and whether it prints black and white or as a draft; the rest is about cells.
    /// </summary>
    public PageSetup PageSetup
    {
        get
        {
            var read = PrintSettings.Read(this);
            var setup = SheetSections.Find(this, "pageSetup");
            var texts = read.HeaderFooter;
            static PageText Text(string? text) => PageText.Parse(text ?? "");
            return new PageSetup
            {
                Orientation = read.Landscape ? PageOrientation.Landscape : PageOrientation.Portrait, PaperSize = read.PaperLeftOut ? 1 : read.PaperSize, Scale = read.Scale, Fit = read.FitToPage ? new PageFit(read.FitWidth, read.FitHeight) : null, FitPages = new PageFit(read.FitWidth, read.FitHeight), Quality = new PageQuality(read.HorizontalDpi, read.VerticalDpi),
                Margins = new PageMargins(read.Left, read.Right, read.Top, read.Bottom, read.Header, read.Footer), CenterHorizontally = read.CenterHorizontally, CenterVertically = read.CenterVertically,
                GridLines = read.Gridlines, Headings = read.Headings, BlackAndWhite = read.BlackAndWhite, Draft = read.Draft, OverThenDown = read.OverThenDown, FirstPageNumber = read.FirstPageNumber,
                Notes = (PrintedNotes)Math.Max(0, Array.IndexOf(PageSetup.NoteNames, (string?)setup?.Attribute("cellComments") ?? "none")), Errors = (PrintedErrors)Math.Max(0, Array.IndexOf(PageSetup.ErrorNames, read.Errors)),
                Header = Text(texts?.OddHeader), Footer = Text(texts?.OddFooter), DifferentEvenPages = texts?.DifferentOddEven ?? false, EvenHeader = Text(texts?.EvenHeader), EvenFooter = Text(texts?.EvenFooter),
                DifferentFirstPage = texts?.DifferentFirst ?? false, FirstHeader = Text(texts?.FirstHeader), FirstFooter = Text(texts?.FirstFooter), HeadersScale = texts?.ScaleWithDocument ?? true,
                HeadersAlign = texts?.AlignWithMargins ?? true,
            };
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            value.Check();
            var cells = Kind != SheetKind.Chart;
            if (cells)
                RangeEditor.Ready(this);
            else
                Drawable();
            var had = PageSetup;
            static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);
            if (cells && value.Fit != null != (had.Fit != null))
                SetProperty("pageSetUpPr", "fitToPage", value.Fit != null, false);
            if (cells && (value.CenterHorizontally, value.CenterVertically, value.GridLines, value.Headings) != (had.CenterHorizontally, had.CenterVertically, had.GridLines, had.Headings))
            {
                SheetSections.Change(this, "printOptions", options =>
                {
                    SheetSections.Flag(options, "horizontalCentered", value.CenterHorizontally, false);
                    SheetSections.Flag(options, "verticalCentered", value.CenterVertically, false);
                    SheetSections.Flag(options, "headings", value.Headings, false);
                    SheetSections.Flag(options, "gridLines", value.GridLines, false);
                    options.SetAttributeValue("gridLinesSet", null);
                });
            }
            if (value.Margins != had.Margins || SheetSections.Find(this, "pageMargins") == null)
            {
                SheetSections.Change(this, "pageMargins", margins =>
                {
                    foreach (var (name, inches) in new[] { ("left", value.Margins.Left), ("right", value.Margins.Right), ("top", value.Margins.Top), ("bottom", value.Margins.Bottom), ("header", value.Margins.Header), ("footer", value.Margins.Footer) })
                        margins.SetAttributeValue(name, Number(inches));
                });
            }
            var unsaid = SheetSections.Find(this, "pageSetup") is not { HasAttributes: true };
            SheetSections.Change(this, "pageSetup", setup =>
            {
                void Set(string name, object? to) => setup.SetAttributeValue(name, to);
                if (value.PaperSize != had.PaperSize)
                {
                    // None at all would mean Letter.
                    Set("paperSize", value.PaperSize);
                    Set("paperWidth", null);
                    Set("paperHeight", null);
                }
                if (cells)
                {
                    // A sheet made to fit keeps no scale of its own.
                    Set("scale", value.Scale == 100 || value.Fit != null ? null : value.Scale);
                    var pages = value.Fit ?? value.FitPages;
                    Set("fitToWidth", pages.Wide != 1 ? pages.Wide : null);
                    Set("fitToHeight", pages.High != 1 ? pages.High : null);
                    Set("pageOrder", value.OverThenDown ? "overThenDown" : null);
                    Set("cellComments", value.Notes == PrintedNotes.None ? null : PageSetup.NoteNames[(int)value.Notes]);
                    Set("errors", value.Errors == PrintedErrors.Displayed ? null : PageSetup.ErrorNames[(int)value.Errors]);
                }
                if (value.Quality != had.Quality)
                {
                    Set("horizontalDpi", value.Quality.Across != 600 ? value.Quality.Across : null);
                    Set("verticalDpi", value.Quality.Down != 600 ? value.Quality.Down : null);
                }
                // A chart sheet that names none prints across.
                Set("orientation", value.Orientation == PageOrientation.Landscape ? "landscape" : !cells || setup.Attribute("orientation") != null || value.PaperSize != 0 ? "portrait" : null);
                SheetSections.Flag(setup, "blackAndWhite", value.BlackAndWhite, false);
                SheetSections.Flag(setup, "draft", value.Draft, false);
                Set("firstPageNumber", value.FirstPageNumber);
                SheetSections.Flag(setup, "useFirstPageNumber", value.FirstPageNumber != null, false);
                // Excel takes an element that names no paper for one of Letter, which it prints smaller on A4: named is the paper the
                // sheet printed on without it. One that was there before without a name goes on to mean Letter, and what a file of
                // LibreOffice does not say stays unsaid.
                if (unsaid && value.PaperSize == 0 && had.PaperSize == 0 && setup.HasAttributes && setup.Attribute("paperSize") == null && setup.Attribute("paperWidth") == null)
                    Set("paperSize", Workbook.Said != null ? 0 : 9);
            });
            if (value.Header == had.Header && value.Footer == had.Footer && value.EvenHeader == had.EvenHeader && value.EvenFooter == had.EvenFooter && value.FirstHeader == had.FirstHeader && value.FirstFooter == had.FirstFooter
                && value.DifferentEvenPages == had.DifferentEvenPages && value.DifferentFirstPage == had.DifferentFirstPage && value.HeadersScale == had.HeadersScale && value.HeadersAlign == had.HeadersAlign)
                return;
            SheetSections.Change(this, "headerFooter", element =>
            {
                SheetSections.Flag(element, "differentOddEven", value.DifferentEvenPages, false);
                SheetSections.Flag(element, "differentFirst", value.DifferentFirstPage, false);
                SheetSections.Flag(element, "scaleWithDoc", value.HeadersScale, true);
                SheetSections.Flag(element, "alignWithMargins", value.HeadersAlign, true);
                element.Elements().Where(e => e.Name.LocalName is "oddHeader" or "oddFooter" or "evenHeader" or "evenFooter" or "firstHeader" or "firstFooter").Remove();
                var made = new List<XElement>();
                foreach (var (name, text) in new[] { ("oddHeader", value.Header), ("oddFooter", value.Footer), ("evenHeader", value.EvenHeader), ("evenFooter", value.EvenFooter), ("firstHeader", value.FirstHeader), ("firstFooter", value.FirstFooter) })
                {
                    if (text.ToString() is { Length: > 0 } written)
                        made.Add(new XElement(element.Name.Namespace + name, char.IsWhiteSpace(written[0]) || char.IsWhiteSpace(written[^1]) ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, written));
                }
                element.AddFirst(made);
            });
        }
    }

    /// <summary>The ranges that print; none where the sheet prints all it holds.</summary>
    public IReadOnlyList<RangeRef> PrintArea => PrintSettings.Read(this).Areas;

    /// <summary>Prints only the ranges given, each on pages of its own; null prints all the sheet holds again.</summary>
    public void SetPrintArea(string? ranges)
    {
        RangeEditor.Ready(this);
        if (ranges == null)
        {
            Workbook.Names.Remove(AreaName, this);
            return;
        }
        Workbook.Names.Put(AreaName, string.Join(",", Ranges(ranges).Select(Absolute)), this);
    }

    /// <summary>The rows that print at the top of every page; null for none.</summary>
    public RangeRef? PrintTitleRows => PrintSettings.Read(this).TitleRows is { } rows ? new RangeRef(rows.First, 0, rows.Last, Grid.Columns - 1) : null;

    /// <summary>The columns that print at the left of every page; null for none.</summary>
    public RangeRef? PrintTitleColumns => PrintSettings.Read(this).TitleColumns is { } columns ? new RangeRef(0, columns.First, Grid.Rows - 1, columns.Last) : null;

    /// <summary>Prints rows ("1:2") at the top and columns ("A:B") at the left of every page; null for none.</summary>
    public void SetPrintTitles(string? rows, string? columns)
    {
        RangeEditor.Ready(this);
        var parts = new List<string>();
        // The columns come first (measured).
        if (columns != null)
            parts.Add(Absolute(ColumnRanges(columns.Replace("$", "", StringComparison.Ordinal)).Single()));
        if (rows != null)
            parts.Add(Absolute(RowRanges(rows.Replace("$", "", StringComparison.Ordinal)).Single()));
        if (parts.Count == 0)
            Workbook.Names.Remove(TitlesName, this);
        else
            Workbook.Names.Put(TitlesName, string.Join(",", parts), this);
    }

    /// <summary>A range as names write it: with the sheet's name and dollar signs (Sheet1!$A$1:$C$10, 'My sheet'!$1:$2).</summary>
    internal string Absolute(RangeRef range)
    {
        static string Row(int row) => "$" + (row + 1).ToString(CultureInfo.InvariantCulture);
        static string Column(int column) => "$" + CellRef.ColumnName(column);
        return Culture.EnUS.SheetName(Name) + "!" + (range.IsWholeColumns ? $"{Column(range.Column)}:{Column(range.LastColumn)}" : range.IsWholeRows ? $"{Row(range.Row)}:{Row(range.LastRow)}"
            : range.IsSingleCell ? Column(range.Column) + Row(range.Row) : $"{Column(range.Column)}{Row(range.Row)}:{Column(range.LastColumn)}{Row(range.LastRow)}");
    }

    /// <summary>
    /// The cells each of the sheet's pages prints, in the order they print, without the titles it repeats: where the
    /// pages begin and end, for a view of the page breaks.
    /// </summary>
    public IReadOnlyList<RangeRef> PageRanges(bool ignorePrintAreas = false) =>
        !HasCells ? [] : [.. new SheetPrint(this, ignorePrintAreas).Pages.Where(p => p.Notes == null).Select(p => new RangeRef(p.Rows.First, p.Columns.First, p.Rows.Last, p.Columns.Last))];

    /// <summary>The rows that begin a new page by hand, from 0.</summary>
    public IReadOnlyList<int> RowBreaks => PrintSettings.Read(this).RowBreaks;

    /// <summary>The columns that begin a new page by hand, from 0.</summary>
    public IReadOnlyList<int> ColumnBreaks => PrintSettings.Read(this).ColumnBreaks;

    /// <summary>Begins a new page with a row.</summary>
    public void AddRowBreak(int row) => Break("rowBreaks", row, Grid.Rows, Grid.Columns - 1, true);

    /// <summary>Begins a new page with a column.</summary>
    public void AddColumnBreak(int column) => Break("colBreaks", column, Grid.Columns, Grid.Rows - 1, true);

    public void RemoveRowBreak(int row) => Break("rowBreaks", row, Grid.Rows, 0, false);
    public void RemoveColumnBreak(int column) => Break("colBreaks", column, Grid.Columns, 0, false);

    /// <summary>Takes the page breaks set by hand away.</summary>
    public void ClearPageBreaks()
    {
        foreach (var name in new[] { "rowBreaks", "colBreaks" })
        {
            if (SheetSections.Find(this, name) != null)
                SheetSections.Change(this, name, e => e.RemoveAll());
        }
    }

    void Break(string name, int at, int count, int last, bool add)
    {
        if (at < 1 || at >= count)
            throw new ArgumentOutOfRangeException(nameof(at), at, "A page break lies before a row or column that has others before it.");
        SheetSections.Change(this, name, breaks =>
        {
            breaks.Elements().Where(e => SheetSections.Number(e, "id") == at).Remove();
            if (add)
            {
                if (breaks.Elements().Count(e => e.Name.LocalName == "brk") >= Openable.MostBreaks)
                    throw new InvalidOperationException("A sheet has no more than 1,023 page breaks in each direction.");
                var made = new XElement(breaks.Name.Namespace + "brk", new XAttribute("id", at), new XAttribute("max", last), new XAttribute("man", "1"));
                if (breaks.Elements().LastOrDefault(e => SheetSections.Number(e, "id") < at) is { } before)
                    before.AddAfterSelf(made);
                else
                    breaks.AddFirst(made);
            }
            var all = breaks.Elements().Count(e => e.Name.LocalName == "brk");
            breaks.SetAttributeValue("count", all == 0 ? null : all);
            breaks.SetAttributeValue("manualBreakCount", breaks.Elements().Count(e => SheetSections.Flag(e, "man", false)) is > 0 and var manual ? manual : null);
        });
    }
}
