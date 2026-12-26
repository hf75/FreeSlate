using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

// What the objects of macros need of charts beside their public interface: the looks and letters of the pieces at the places those of shapes are told and changed at, and values that are no cells.

public sealed partial class ShapeLook
{
    /// <summary>Says how the picture that fills a column of a chart lies in it.</summary>
    internal void LayPicture(PictureLayout layout, double unit) => change(() => Laid(layout, unit));

    /// <summary>The place the look is said at.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="fill">The fill the chart gives where nothing is said; null for none.</param>
    /// <param name="line">The same of the line.</param>
    internal FormatPlace PlaceIn(Workbook book, Func<XElement?>? fill = null, Func<XElement?>? line = null) =>
        new ChartLookPlace(book, Home?.Invoke().Part, () => Properties, () => Made, change, fill, line);
}

/// <summary>Where the look of a piece of a chart is said.</summary>
sealed class ChartLookPlace(Workbook book, string? part, Func<XElement?> properties, Func<XElement> made, Action<Action> change, Func<XElement?>? fill, Func<XElement?>? line) : FormatPlace(book, properties, made, change, Dml.ShapeOrder)
{
    public override string? PicturePart => part;

    public override XElement? StyledFill => fill?.Invoke();

    public override XElement? StyledLine => line?.Invoke();

    public override bool IsOfChart => Properties?.Parent?.Name.LocalName is not ("dLbls" or "dLbl");
}

public sealed partial class ChartText
{
    /// <summary>The text of the piece, or where it says how the letters of a text look that the chart makes up.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="size">The size of letters nothing is said of.</param>
    /// <param name="write">Writes the text out that the chart makes up; null for pieces that have none of their own.</param>
    /// <param name="bold">Whether those letters are bold.</param>
    internal DrawingText TextIn(Workbook book, double size, Action? write = null, bool bold = false) => TextOf(owner, book, size, 1, write, bold);

    /// <summary>The font latin letters of the piece are written in: its own, that of the chart, or the theme's.</summary>
    internal string FamilyIn(Workbook book)
    {
        var (piece, theme) = (owner(), book.DrawingColors.Theme);
        var ns = piece.Name.Namespace;
        var said = new[] { piece.Element(ns + "tx")?.Element(ns + "rich"), piece.Element(ns + "txPr"), piece.Ancestors().LastOrDefault()?.Element(ns + "txPr") }
            .Select(body => (string?)body?.Descendants(A + "latin").FirstOrDefault()?.Attribute("typeface")).FirstOrDefault(family => family is { Length: > 0 });
        return said != null && theme.ResolveTypeface(said) is { Length: > 0 } own ? own : theme.MinorLatin;
    }

    /// <summary>The texts of all pieces that take these letters over, the chart's own first.</summary>
    internal IReadOnlyList<DrawingText> TextsIn(Workbook book) =>
        [TextIn(book, 10), .. (Pieces?.Invoke() ?? []).Select(p => TextOf(() => p.Piece, book, 10 * p.Size, p.Size, null))];

    DrawingText TextOf(Func<XElement> piece, Workbook book, double size, double scale, Action? write, bool bold = false)
    {
        XElement? Body()
        {
            var element = piece();
            var ns = element.Name.Namespace;
            return element.Element(ns + "tx")?.Element(ns + "rich") ?? element.Element(ns + "txPr");
        }
        static XElement? LettersOf(XElement? of) => of?.Element(of.Name.Namespace + "txPr")?.Element(A + "p")?.Element(A + "pPr")?.Element(A + "defRPr");
        // The chart's own letters are those of its root; those of the labels of a series come before them for a single one.
        XElement? Above()
        {
            var chart = LettersOf(piece().Ancestors().LastOrDefault());
            if (LettersOf(Else?.Invoke()) is not { } usual || chart == null)
                return LettersOf(Else?.Invoke()) ?? chart;
            var both = new XElement(usual);
            both.Add(chart.Attributes().Where(a => both.Attribute(a.Name) == null), chart.Elements().Where(e => both.Element(e.Name) == null));
            return both;
        }
        return new DrawingText(book, Body, () =>
        {
            if (Body() is { } there)
                return there;
            _ = Looks(piece(), true).Count();
            return Body() ?? throw new InvalidOperationException("This piece of the chart has no text.");
        }, change) { UsualSize = size, UsualBold = bold, Scale = scale, Charted = true, WriteOut = write, Above = (Above, size >= 18 ? 1.2 : 1) };
    }
}

public sealed partial class Chart
{
    const string StyleRelation = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";

    /// <summary>
    /// The number of the chart's style: 201 and on for those of today, whose part the chart has, 1 to 48 for those of 2007, 2 where none is said. A number set is kept with the chart where it is one of the
    /// first 48; the looks of its pieces stay as they are.
    /// </summary>
    internal int StyleNumber
    {
        get
        {
            var package = Sheet.Workbook.Package;
            if (package.Relationships(Part).FirstOrDefault(r => r.Type == StyleRelation && !r.External) is { } link && package.Exists(link.Target)
                && int.TryParse((string?)Sheet.Workbook.Parts.Read(link.Target).Root?.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                return id;
            return (int)(Number(Root, "style") ?? Number(Root.Elements().FirstOrDefault(e => e.Name.LocalName == "AlternateContent")?.Elements().FirstOrDefault(e => e.Name.LocalName == "Fallback"), "style") ?? 2);
        }
        set
        {
            if (value <= 48 && !Extended && value != StyleNumber)
                Change(() =>
                {
                    Root.Elements().Where(e => e.Name.LocalName == "AlternateContent").Remove();
                    Set(Root, "style", value.ToString(CultureInfo.InvariantCulture), Space);
                });
        }
    }

    /// <summary>Whether values beyond the end of their axis show their labels (Excel's ShowDataLabelsOverMaximum): in charts of 2007, which say nothing of it, they do.</summary>
    internal bool LabelsBeyond
    {
        get => Flag(Body, "showDLblsOverMax", true);
        set => Change(() => Set(Body, "showDLblsOverMax", value, ChartXml.Body));
    }

    /// <summary>Gives the chart the title Excel makes: the name of the only series, else words that ask for one.</summary>
    internal void MakeTitle()
    {
        if (HasTitle)
            return;
        if (Extended)
        {
            Title = ExtendedMarkup.TitleWords(Sheet.Workbook.Culture, false);
            return;
        }
        Change(() =>
        {
            Put(Body, NewTitle(), ChartXml.Body);
            Set(Body, "autoTitleDeleted", false, ChartXml.Body);
        });
    }

    /// <summary>Whether a title stands above: the chart's own, or the name of the series that names it, which Excel shows of itself until somebody takes it away; macros learn of none then (measured: vbaexcel3/12, Titles).</summary>
    internal bool ShowsTitle => HasTitle || !Extended && !Says(Body, "autoTitleDeleted") && Namer is { IsNamed: true };

    /// <summary>The words the title shows, those Excel makes up included.</summary>
    internal string TitleShown => Title ?? (!HasTitle && ShowsTitle ? Series[0].Name : null) ?? ExtendedMarkup.TitleWords(Sheet.Workbook.Culture, false);

    /// <summary>Adds a series that shows no cells yet: one value, 1, as Excel begins it (Series.Formula is =SERIES(,,{1},1) then).</summary>
    internal ChartSeries AddSeries()
    {
        if (Extended)
            throw new InvalidOperationException($"A chart of the kind {Kind} takes a series only with its cells.");
        var made = AddSeries(Sheet.HasCells ? "A1" : Culture.EnUS.SheetName((Sheet.Workbook.Sheets.FirstOrDefault(s => s.HasCells) ?? throw new InvalidOperationException("The workbook has no cells.")).Name) + "!A1");
        made.SetValues(["1"], true);
        return made;
    }
}

public sealed partial class ChartAxis
{
    /// <summary>Gives the axis a title with the words Excel asks for one with.</summary>
    internal void MakeTitle()
    {
        if (!HasTitle)
            Title = ExtendedMarkup.TitleWords(chart.Sheet.Workbook.Culture, true);
    }

    /// <summary>Whether the axis has a title.</summary>
    internal bool HasTitle => Element.Element(Element.Name.Namespace + "title") != null;
}

public sealed partial class ChartSeries
{
    /// <summary>The names of the pieces that hold the values, the categories and the sizes, in charts of points and in others.</summary>
    string PieceOf(bool values, bool sizes = false) => sizes ? "bubbleSize" : Group.Name.LocalName is "scatterChart" or "bubbleChart" ? values ? "yVal" : "xVal" : values ? "val" : "cat";

    /// <summary>Has the series show numbers or texts that are said in the chart itself, not in cells: {1,2,3} in Excel's words.</summary>
    /// <param name="points">The numbers in the way files write them, or the texts; null for one that is missing.</param>
    /// <param name="numbers">Whether they are numbers.</param>
    /// <param name="part">What they are: the values, the categories or the sizes.</param>
    internal void SetValues(IReadOnlyList<string?> points, bool numbers, SeriesPart part = SeriesPart.Values)
    {
        if (Extended)
            throw new InvalidOperationException($"A series of a chart of the kind {Kind} takes its values from cells.");
        if (points.Count > 1 << 15)
            throw new InvalidOperationException("A series says no more than 32768 values itself.");
        chart.Free();
        var held = new XElement(C + (numbers ? "numLit" : "strLit"), numbers ? new XElement(C + "formatCode", "General") : null,
            new XElement(C + "ptCount", new XAttribute("val", points.Count.ToString(CultureInfo.InvariantCulture))),
            points.Select((p, i) => p == null ? null : new XElement(C + "pt", new XAttribute("idx", i.ToString(CultureInfo.InvariantCulture)), new XElement(C + "v", p))));
        chart.Change(() => Put(Element, new XElement(C + PieceOf(part == SeriesPart.Values, part == SeriesPart.Sizes), held), Series));
    }

    /// <summary>
    /// What a series of a chart of a pivot table shows, which the chart keeps: its values in the way files write them, null for an empty one, or the names of its points, those of several fields in one
    /// text. Null for a series of cells.
    /// </summary>
    internal IReadOnlyList<string?>? Held(SeriesPart part)
    {
        if (part == SeriesPart.Sizes || !chart.OfTable)
            return null;
        if (part == SeriesPart.Categories)
            return Pivot.PivotCharts.PointNames(Element).ConvertAll(n => string.Join(" ", n.Split('\n').Reverse()));
        var cache = Element.Element(C + "val");
        var points = new string?[(int)Math.Clamp(Editing.SheetSections.Number(cache?.Descendants(C + "ptCount").FirstOrDefault(), "val") ?? 0, 0, 1 << 20)];
        foreach (var point in cache?.Descendants(C + "pt") ?? [])
        {
            if (Editing.SheetSections.Number(point, "idx") is >= 0 and var index && index < points.Length)
                points[(int)index] = point.Element(C + "v")?.Value;
        }
        return points;
    }

    /// <summary>The number format of the values the chart of a pivot table keeps; null for a series of cells.</summary>
    internal string? HeldFormat => chart.OfTable ? Element.Element(C + "val")?.Descendants(C + "formatCode").FirstOrDefault()?.Value : null;

    /// <summary>What the series says itself of its values, categories or sizes; null where it has none or takes them from cells.</summary>
    internal (bool Numbers, IReadOnlyList<string?> Points)? Literal(SeriesPart part)
    {
        if (Extended || Element.Element(C + PieceOf(part == SeriesPart.Values, part == SeriesPart.Sizes))?.Elements().FirstOrDefault(e => e.Name.LocalName is "numLit" or "strLit") is not { } held)
            return null;
        var points = new string?[(int)Math.Clamp(Number(held, "ptCount") ?? 0, 0, 1 << 15)];
        foreach (var point in held.Elements(C + "pt"))
        {
            if (Editing.SheetSections.Number(point, "idx") is >= 0 and var index && index < points.Length)
                points[(int)index] = point.Element(C + "v")?.Value;
        }
        return (held.Name.LocalName == "numLit", points);
    }
}

/// <summary>What a series shows of cells.</summary>
enum SeriesPart
{
    Values,
    Categories,
    Sizes,
}
