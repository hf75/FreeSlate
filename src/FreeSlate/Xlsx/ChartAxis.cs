using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>An axis of a chart: the one of the categories, of the values, or of the series in depth.</summary>
public sealed class ChartAxis
{
    readonly Chart chart;
    readonly string id;

    internal ChartAxis(Chart chart, XElement element)
    {
        this.chart = chart;
        id = Val(element, "axId") ?? "";
    }

    internal XElement Element => chart.Plot.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && Val(e, "axId") == id) ?? throw new InvalidOperationException("The chart has no such axis any more.");

    /// <summary>The axis this one crosses.</summary>
    XElement? Other => Val(Element, "crossAx") is { } other ? chart.Plot.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && Val(e, "axId") == other) : null;

    XElement Scaling => SheetSections.Child(Element, "scaling", Axis);

    /// <summary>Whether the axis stands at the side of the chart, not beneath it.</summary>
    bool Upright => Val(Element, "axPos") is "l" or "r";

    /// <summary>Whether the axis shows dates, evenly by the days between them.</summary>
    public bool ShowsDates => Element.Name.LocalName == "dateAx";

    /// <summary>Whether the axis shows; one hidden still has its scale.</summary>
    public bool Visible
    {
        get => !Flag(Element, "delete", false);
        set => chart.Change(() => Set(Element, "delete", !value, Axis));
    }

    /// <summary>The text of the axis' title; null for none.</summary>
    public string? Title
    {
        get => Chart.TitleOf(Element);
        set => chart.Change(() => Chart.SetTitle(Element, value, null, Axis, () => ChartMarkup.AxisTitle("", Upright)));
    }

    /// <summary>The cell the axis' title shows: =Sheet1!$A$1; null for a text of its own.</summary>
    public string? TitleFormula
    {
        get => Chart.TitleFormulaOf(Element);
        set => chart.Change(() => Chart.SetTitle(Element, null, value == null ? null : ChartSource.Absolute(chart.Sheet, value), Axis, () => ChartMarkup.AxisTitle("", Upright)), true);
    }

    /// <summary>How the letters of the axis' title look.</summary>
    public ChartText TitleText => new(() => Element.Element(C + "title") ?? throw new InvalidOperationException("The axis has no title."), change => chart.Change(change), Charts.ChartXml.Title);

    /// <summary>Where the axis begins and ends, and how far its units are apart; null for what the values ask for. Dates count as days.</summary>
    public double? Minimum { get => Number(Element.Element(C + "scaling"), "min"); set => Scale("min", value); }

    public double? Maximum { get => Number(Element.Element(C + "scaling"), "max"); set => Scale("max", value); }

    void Scale(string name, double? value) => chart.Change(() => Set(Scaling, name, value is { } given ? Charts.ChartXml.Text(Finite(given)) : null, Charts.ChartXml.Scaling));

    static double Finite(double value) => double.IsFinite(value) ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "An axis is scaled by numbers.");

    public double? MajorUnit { get => Number(Element, "majorUnit"); set => Unit("majorUnit", value); }

    public double? MinorUnit { get => Number(Element, "minorUnit"); set => Unit("minorUnit", value); }

    void Unit(string name, double? value)
    {
        if (value is not null and not > 0)
            throw new ArgumentOutOfRangeException(nameof(value), value, "The units of an axis are apart by more than nothing.");
        chart.Change(() => Set(Element, name, value is { } unit ? Charts.ChartXml.Text(unit) : null, Axis));
    }

    /// <summary>The base of a logarithmic scale, 2 to 1000; null for an even one.</summary>
    public double? LogBase
    {
        get => Number(Element.Element(C + "scaling"), "logBase");
        set
        {
            if (value is < 2 or > 1000)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The base of a logarithmic scale lies between 2 and 1000.");
            Scale("logBase", value);
        }
    }

    /// <summary>Whether the axis runs from its end to its beginning; the axis that crosses it goes to the other side then.</summary>
    public bool Reversed
    {
        get => Val(Element.Element(C + "scaling"), "orientation") == "maxMin";
        set
        {
            if (value != Reversed)
                chart.Change(() =>
                {
                    Set(Scaling, "orientation", value ? "maxMin" : "minMax", Charts.ChartXml.Scaling);
                    Turn(Other);
                });
        }
    }

    /// <summary>Puts an axis at the side across from where it stands.</summary>
    static void Turn(XElement? axis)
    {
        if (axis != null)
            Set(axis, "axPos", Val(axis, "axPos") switch { "l" => "r", "r" => "l", "b" => "t", _ => "b" }, Axis);
    }

    /// <summary>The number format of the labels in the notation of files; null for that of the cells.</summary>
    public string? NumberFormat
    {
        get => Element.Element(C + "numFmt") is { } format && !SheetSections.Flag(format, "sourceLinked", false) ? (string?)format.Attribute("formatCode") : null;
        set => chart.Change(() =>
        {
            var format = SheetSections.Child(Element, "numFmt", Axis);
            format.ReplaceAttributes(new XAttribute("formatCode", value ?? "General"), new XAttribute("sourceLinked", value == null ? "1" : "0"));
        });
    }

    /// <summary>Whether lines go through the chart at the axis' units.</summary>
    public bool GridLines { get => Element.Element(C + "majorGridlines") != null; set => Grid("majorGridlines", value, 15); }

    public bool MinorGridLines { get => Element.Element(C + "minorGridlines") != null; set => Grid("minorGridlines", value, 5); }

    void Grid(string name, bool shown, int shade)
    {
        if (shown == (Element.Element(C + name) != null))
            return;
        chart.Change(() =>
        {
            if (shown)
                Put(Element, ChartMarkup.Parse(ChartMarkup.Gridlines(name, shade)), Axis);
            else
                Element.Elements(C + name).Remove();
        });
    }

    /// <summary>The look of the grid lines at the axis' units.</summary>
    public ShapeLook GridLineLook => Lines("majorGridlines");

    public ShapeLook MinorGridLineLook => Lines("minorGridlines");

    ShapeLook Lines(string name) => new(() => Element.Element(C + name) ?? throw new InvalidOperationException("The axis has no such grid lines."), "spPr", change => chart.Change(change), 9525, ["spPr"]);

    static TickMarks Marks(string? value, TickMarks usual) => value switch { "none" => TickMarks.None, "out" => TickMarks.Outside, "in" => TickMarks.Inside, "cross" => TickMarks.Cross, _ => usual };

    static string Marks(TickMarks marks) => marks switch { TickMarks.Outside => "out", TickMarks.Inside => "in", TickMarks.Cross => "cross", _ => "none" };

    public TickMarks MajorTicks { get => Marks(Val(Element, "majorTickMark"), TickMarks.Cross); set => chart.Change(() => Set(Element, "majorTickMark", Marks(value), Axis)); }

    public TickMarks MinorTicks { get => Marks(Val(Element, "minorTickMark"), TickMarks.Cross); set => chart.Change(() => Set(Element, "minorTickMark", Marks(value), Axis)); }

    /// <summary>Where the axis has its labels.</summary>
    public TickLabels Labels
    {
        get => Val(Element, "tickLblPos") switch { "low" => TickLabels.Low, "high" => TickLabels.High, "none" => TickLabels.None, _ => TickLabels.NextTo };
        set => chart.Change(() => Set(Element, "tickLblPos", value switch { TickLabels.Low => "low", TickLabels.High => "high", TickLabels.None => "none", _ => "nextTo" }, Axis));
    }

    /// <summary>How many categories a label stands for, and a mark; null for what the room asks for.</summary>
    public int? LabelEvery { get => (int?)Number(Element, "tickLblSkip"); set => Every("tickLblSkip", value); }

    public int? MarkEvery { get => (int?)Number(Element, "tickMarkSkip"); set => Every("tickMarkSkip", value); }

    void Every(string name, int? value)
    {
        if (value is < 1 or > 31999)
            throw new ArgumentOutOfRangeException(nameof(value), value, "One label or mark in 1 to 31999.");
        chart.Change(() => Set(Element, name, value?.ToString(System.Globalization.CultureInfo.InvariantCulture), Axis));
    }

    /// <summary>
    /// The value of this axis where the other one crosses it (a category by its number from 1); null for where it crosses of
    /// itself: at zero, or the end next to it.
    /// </summary>
    public double? CrossesAt
    {
        // What a file says of an axis is where it crosses the other one.
        get => Number(Other, "crossesAt");
        set => Cross(null, value);
    }

    /// <summary>Whether the other axis crosses this one at its end: it stands at the chart's far side then.</summary>
    public bool CrossesAtMaximum
    {
        get => Val(Other, "crosses") == "max";
        set
        {
            if (value != CrossesAtMaximum)
                Cross(value ? "max" : null, null);
        }
    }

    void Cross(string? where, double? at)
    {
        if (Other is not { } other)
            throw new InvalidOperationException("No axis crosses this one.");
        chart.Change(() =>
        {
            var far = Val(other, "crosses") == "max";
            other.Elements(C + "crosses").Remove();
            other.Elements(C + "crossesAt").Remove();
            if (at is { } value)
                Set(other, "crossesAt", Charts.ChartXml.Text(Finite(value)), Axis);
            else
                Set(other, "crosses", where ?? "autoZero", Axis);
            if (far != (where == "max"))
                Turn(other);
        });
    }

    /// <summary>Whether the points of a category axis stand between its marks (as columns do), not on them.</summary>
    public bool BetweenMarks
    {
        get => Val(Element.Name.LocalName == "valAx" ? Element : Other, "crossBetween") != "midCat";
        set
        {
            // It is the value axis that says where it crosses the categories.
            var axis = Element.Name.LocalName == "valAx" ? Element : Other ?? throw new InvalidOperationException("No axis crosses this one.");
            chart.Change(() => Set(axis, "crossBetween", value ? "between" : "midCat", Axis));
        }
    }

    /// <summary>The look of the axis' line.</summary>
    public ShapeLook Look => new(() => Element, "spPr", change => chart.Change(change), 9525, Axis);

    /// <summary>How the letters of the labels look.</summary>
    public ChartText Text => new(() => Element, change => chart.Change(change), Axis);
}
