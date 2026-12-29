using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>The bodies the columns of a chart in three dimensions can have.</summary>
public enum ColumnShape
{
    Box,
    Pyramid,
    /// <summary>A pyramid cut off where its value ends: its tip lies at the highest value of the chart.</summary>
    PyramidToMaximum,
    Cylinder,
    Cone,
    ConeToMaximum,
}

public sealed partial class ChartSeries
{
    // --- The mean ------------------------------------------------------------------------------------------------------

    /// <summary>
    /// Whether a line across the plot shows the mean of the values, as LibreOffice draws it. OpenDocument has a word for it. Excel has no such line:
    /// it passes over the note of it that its own formats keep, and drops that when it saves the workbook.
    /// </summary>
    /// <exception cref="InvalidOperationException">This kind of chart has no lines that are calculated from its values.</exception>
    public bool ShowsMean
    {
        get => Pptx.Charts.ChartRemarks.Piece(Element, "mean") != null;
        set
        {
            if (value == ShowsMean)
                return;
            if (value)
                Measured(true);
            chart.Change(() => Pptx.Charts.ChartRemarks.Put(Element, "mean", value ? [new XElement(C + "spPr")] : null));
        }
    }

    /// <summary>The look of the line that shows the mean of the values.</summary>
    public ShapeLook MeanLook => ShowsMean
        ? new(() => Pptx.Charts.ChartRemarks.Piece(Element, "mean") ?? throw new InvalidOperationException("The series does not show its mean."), "spPr", c => chart.Change(c), 9525, ["spPr"])
        : throw new InvalidOperationException("The series does not show its mean.");

    // --- Trend lines ----------------------------------------------------------------------------------------------------

    static readonly string[] TrendPieces = ["name", "spPr", "trendlineType", "order", "period", "forward", "backward", "intercept", "dispRSqr", "dispEq", "trendlineLbl", "extLst"];
    static readonly string[] TrendTexts = ["layout", "tx", "numFmt", "spPr", "txPr", "extLst"];

    XElement TrendElement(int index) => Element.Elements(C + "trendline").ElementAtOrDefault(index) ?? throw new ArgumentOutOfRangeException(nameof(index), index, "The series has no such trend line.");

    /// <summary>The look of a trend line, by its place in <see cref="Trendlines"/>.</summary>
    public ShapeLook TrendlineLook(int index)
    {
        _ = TrendElement(index);
        return new(() => TrendElement(index), "spPr", c => chart.Change(c), 19050, TrendPieces);
    }

    /// <summary>How the letters of the equation look that a trend line shows.</summary>
    public ChartText TrendlineText(int index) => new(() => TrendElement(index).Element(C + "trendlineLbl") ?? throw new InvalidOperationException("The trend line shows no equation."), c => chart.Change(c), TrendTexts);

    /// <summary>The look of the equation a trend line shows: what is behind the letters and around them.</summary>
    public ShapeLook TrendlineTextLook(int index) => new(() => TrendElement(index).Element(C + "trendlineLbl") ?? throw new InvalidOperationException("The trend line shows no equation."), "spPr", c => chart.Change(c), 9525, TrendTexts) { Home = chart.Home };

    /// <summary>The words somebody put at a trend line instead of its equation; null for what it says itself.</summary>
    public string? TrendlineWords(int index) => TrendElement(index).Element(C + "trendlineLbl") is { } label ? Chart.WordsOf(label) : null;

    /// <summary>Puts words at a trend line that shows its equation or how well it fits; null gives it back what it says itself.</summary>
    public void SetTrendlineWords(int index, string? words)
    {
        var label = TrendElement(index).Element(C + "trendlineLbl") ?? throw new InvalidOperationException("The trend line shows no equation.");
        chart.Change(() => Chart.SetWords(label, words, TrendTexts));
    }

    /// <summary>The number format of the equation, in the notation of files; null for the usual one.</summary>
    public string? TrendlineFormat(int index) => TrendElement(index).Element(C + "trendlineLbl")?.Element(C + "numFmt") is { } format && (string?)format.Attribute("formatCode") is { } code && code != "General" ? code : null;

    public void SetTrendlineFormat(int index, string? code)
    {
        var label = TrendElement(index).Element(C + "trendlineLbl") ?? throw new InvalidOperationException("The trend line shows no equation.");
        chart.Change(() => Put(label, new XElement(C + "numFmt", new XAttribute("formatCode", code ?? "General"), new XAttribute("sourceLinked", "0")), TrendTexts));
    }

    /// <summary>What a trend line says of itself: its equation, and how well it fits; null where it shows neither.</summary>
    internal string? TrendlineSays(int index, IReadOnlyList<(double X, double Y)> points) =>
        Pptx.Charts.ChartRenderer.TrendWords(TrendElement(index), [.. points.Select((p, i) => (i, p.X, p.Y))], chart.Sheet.Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? CultureInfo.GetCultureInfo("de-DE") : CultureInfo.InvariantCulture, chart.Sheet.Workbook.Office2007);

    /// <summary>Gives a trend line other settings, its look kept.</summary>
    public void SetTrendline(int index, Trendline line)
    {
        ArgumentNullException.ThrowIfNull(line);
        Checked(line);
        _ = TrendElement(index);
        chart.Change(() =>
        {
            var had = TrendElement(index);
            var made = chart.Made(ChartMarkup.Trend(line, TrendKinds[(int)line.Kind], Index));
            foreach (var name in new[] { "spPr", "extLst" })
            {
                if (had.Element(C + name) is { } kept)
                    Put(made, new XElement(kept), TrendPieces);
            }
            if (made.Element(C + "trendlineLbl") is { } label && had.Element(C + "trendlineLbl") is { } before)
                label.ReplaceWith(new XElement(before));
            had.ReplaceWith(made);
        });
    }

    public void DeleteTrendline(int index)
    {
        _ = TrendElement(index);
        chart.Change(() => TrendElement(index).Remove());
    }

    // --- Error bars -----------------------------------------------------------------------------------------------------

    static readonly string[] ErrorPieces = ["errDir", "errBarType", "errValType", "noEndCap", "plus", "minus", "val", "spPr", "extLst"];

    XElement? ErrorElement(bool across) => Element.Elements(C + "errBars").FirstOrDefault(e => (Val(e, "errDir") == "x") == across);

    /// <summary>The bars that show how far the x values of points and bubbles may be off; null for none.</summary>
    public ErrorBars? HorizontalErrorBars { get => ErrorsOf(true); set => ErrorsOf(true, value); }

    ErrorBars? ErrorsOf(bool across)
    {
        if (ErrorElement(across) is not { } bars)
            return null;
        var kind = Array.IndexOf(Amounts, Val(bars, "errValType"));
        return new ErrorBars((ErrorAmount)Math.Max(0, kind), Number(bars, "val") ?? 1)
        {
            Plus = Val(bars, "errBarType") != "minus", Minus = Val(bars, "errBarType") != "plus", Cap = !chart.Says(bars, "noEndCap"),
            PlusValues = kind == (int)ErrorAmount.Custom ? OwnAmounts(bars.Element(C + "plus")) : null, MinusValues = kind == (int)ErrorAmount.Custom ? OwnAmounts(bars.Element(C + "minus")) : null,
        };
    }

    /// <summary>Amounts of cells, or written out: {1,2,3}.</summary>
    static string? OwnAmounts(XElement? side) => side?.Element(C + "numRef")?.Element(C + "f")?.Value
        ?? (side?.Element(C + "numLit") is { } literal ? "{" + string.Join(",", literal.Elements(C + "pt").OrderBy(p => SheetSections.Number(p, "idx")).Select(p => p.Element(C + "v")?.Value)) + "}" : null);

    void ErrorsOf(bool across, ErrorBars? value)
    {
        if (value != null)
        {
            Measured(false);
            if (across && Group.Name.LocalName is not ("scatterChart" or "bubbleChart"))
                throw new InvalidOperationException("Only points and bubbles have error bars along both axes.");
        }
        if (value is { Plus: false, Minus: false })
            throw new ArgumentException("Error bars go up or down, or both ways.", nameof(value));
        chart.Change(() =>
        {
            var had = ErrorElement(across);
            if (value == null)
            {
                had?.Remove();
                return;
            }
            // The bars both ways end alike.
            if (ErrorElement(!across) is { } beside)
                Set(beside, "noEndCap", !value.Cap, ErrorPieces);
            var made = chart.Made(ChartMarkup.Errors(value, Amounts[(int)value.Amount], Group.Name.LocalName != "barChart", across,
                value.Amount == ErrorAmount.Custom ? OwnAmounts("plus", value.PlusValues) + OwnAmounts("minus", value.MinusValues) : ""));
            // The bars of a series keep their look.
            if (had?.Element(C + "spPr") is { } look)
                Put(made, new XElement(look), ErrorPieces);
            if (had != null)
                had.ReplaceWith(made);
            else if (ErrorElement(!across) is { } other)
                (across ? new Action<object>(other.AddAfterSelf) : other.AddBeforeSelf)(made);
            else
                Put(Element, made, Series);
        }, value?.Amount == ErrorAmount.Custom);
    }

    string OwnAmounts(string side, string? values)
    {
        if (values == null)
            return "";
        var text = values.Trim();
        if (text.StartsWith('{') || double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
        {
            var numbers = text.Trim('{', '}').Split([',', ';'], StringSplitOptions.TrimEntries).Select(n => double.TryParse(n, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)
                ? number : throw new FormatException($"'{values}' holds no numbers.")).ToList();
            return $"<c:{side}><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val=\"{numbers.Count.ToString(CultureInfo.InvariantCulture)}\"/>"
                + string.Concat(numbers.Select((n, i) => $"<c:pt idx=\"{i.ToString(CultureInfo.InvariantCulture)}\"><c:v>{Text(n)}</c:v></c:pt>")) + $"</c:numLit></c:{side}>";
        }
        return ChartMarkup.Reference(side, ChartSource.Absolute(chart.Sheet, text), false);
    }

    /// <summary>The line of the error bars.</summary>
    public ShapeLook ErrorBarLook => Bars(false);

    public ShapeLook HorizontalErrorBarLook => Bars(true);

    ShapeLook Bars(bool across) => new(() => ErrorElement(across) ?? throw new InvalidOperationException("The series has no error bars."), "spPr", c => chart.Change(c), 9525, ErrorPieces);

    // --- Columns in three dimensions ------------------------------------------------------------------------------------

    static readonly string[] Shapes = ["box", "pyramid", "pyramidToMax", "cylinder", "cone", "coneToMax"];

    /// <summary>The body of the columns of a chart in three dimensions.</summary>
    public ColumnShape Shape
    {
        get => (ColumnShape)Math.Max(0, Array.IndexOf(Shapes, Val(Element, "shape") ?? Val(Group, "shape")));
        set
        {
            if (Extended || Group.Name.LocalName != "bar3DChart")
                throw new InvalidOperationException("Only the columns of a chart in three dimensions have a shape.");
            chart.Change(() => Set(Element, "shape", Shapes[(int)value], Series));
        }
    }
}
