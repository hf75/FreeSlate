using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>An axis of a chart: the one of the categories, of the values, or of the series in depth.</summary>
public sealed partial class ChartAxis
{
    readonly Chart chart;
    readonly string id;

    internal ChartAxis(Chart chart, XElement element)
    {
        this.chart = chart;
        id = chart.Extended ? (string?)element.Attribute("id") ?? "" : Val(element, "axId") ?? "";
    }

    /// <summary>Whether the axis is one of a chart of a newer kind, which says things in other words.</summary>
    bool Extended => chart.Extended;

    string[] Pieces => Extended ? ExtendedXml.Axis : Axis;

    internal XElement Element => Extended
        ? chart.Plot.Elements(ExtendedXml.Cx + "axis").FirstOrDefault(e => (string?)e.Attribute("id") == id) ?? throw new InvalidOperationException("The chart has no such axis any more.")
        : chart.Plot.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && Val(e, "axId") == id) ?? throw new InvalidOperationException("The chart has no such axis any more.");

    /// <summary>The axis this one crosses.</summary>
    XElement? Other => Val(Element, "crossAx") is { } other ? chart.Plot.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && Val(e, "axId") == other) : null;

    XElement Scaling => SheetSections.Child(Element, "scaling", Axis);

    /// <summary>The groups of series that stand on the axis.</summary>
    internal IEnumerable<ChartGroup> Groups => chart.Groups.Where(g => g.StandsOn(id));

    /// <summary>Whether the axis stands at the side of the chart, not beneath it.</summary>
    bool Upright => Val(Element, "axPos") is "l" or "r";

    /// <summary>Whether the axis shows dates, evenly by the days between them.</summary>
    public bool ShowsDates
    {
        get
        {
            var name = Extended ? "" : Element.Name.LocalName;
            return name is "catAx" or "dateAx" && (chart.Says(Element, "auto") && Dated() is { } dates ? dates : name == "dateAx");
        }
    }

    /// <summary>Makes an axis that found dates in its cells one of dates in the file, too: those alone have a scale of days.</summary>
    void Settle()
    {
        if (!Extended && Element.Name.LocalName == "catAx" && ShowsDates)
            chart.Change(() => ChartCaches.Turn(Element, true, Fitting));
    }

    /// <summary>Changes a setting the axes of the newer kinds of charts do not have.</summary>
    void Change(string setting, Action change, bool values = false)
    {
        chart.Classic(setting + " for its axes");
        chart.Change(change, values);
    }

    /// <summary>Whether the axis shows; one hidden still has its scale.</summary>
    public bool Visible
    {
        get => Extended ? !SheetSections.Flag(Element, "hidden", false) : !chart.Says(Element, "delete");
        set => chart.Change(() =>
        {
            if (Extended)
                SheetSections.Flag(Element, "hidden", !value, false);
            else
            {
                Set(Element, "delete", !value, Axis);
                if (value)
                    chart.Clothe(Element);
            }
        });
    }

    /// <summary>The text of the axis' title; null for none.</summary>
    public string? Title
    {
        get => Extended ? ExtendedXml.TextOf(Element.Element(ExtendedXml.Cx + "title")) : Chart.TitleOf(Element);
        set => chart.Change(() =>
        {
            if (Extended)
                ExtendedCharts.SetTitle(chart, Element, value, null, ExtendedXml.Axis, "<cx:title/>");
            else
                Chart.SetTitle(Element, value, null, Axis, () => chart.Made(ChartMarkup.AxisTitle("", Upright)));
        }, Extended);
    }

    /// <summary>The cell the axis' title shows: =Sheet1!$A$1; null for a text of its own.</summary>
    public string? TitleFormula
    {
        get => Extended ? ExtendedCharts.FormulaOf(chart, Element.Element(ExtendedXml.Cx + "title")) : Chart.TitleFormulaOf(Element);
        set
        {
            var formula = value == null ? null : ChartSource.Absolute(chart.Sheet, value);
            chart.Change(() =>
            {
                if (Extended)
                    ExtendedCharts.SetTitle(chart, Element, null, formula, ExtendedXml.Axis, "<cx:title/>");
                else
                    Chart.SetTitle(Element, null, formula, Axis, () => chart.Made(ChartMarkup.AxisTitle("", Upright)));
            }, true);
        }
    }

    /// <summary>How the letters of the axis' title look.</summary>
    public ChartText TitleText => new(TitleElement, change => chart.Change(change), Extended ? ExtendedXml.Title : Charts.ChartXml.Title) { Culture = chart.Sheet.Workbook.Culture };

    /// <summary>The fill and the line of the axis' title.</summary>
    public ShapeLook TitleLook => new(TitleElement, "spPr", change => chart.Change(change), 9525, Extended ? ExtendedXml.Title : Charts.ChartXml.Title) { Home = chart.Home };

    XElement TitleElement() => Element.Element(Element.Name.Namespace + "title") ?? throw new InvalidOperationException("The axis has no title.");

    /// <summary>Where the axis begins and ends, and how far its units are apart; null for what the values ask for. Dates count as days.</summary>
    public double? Minimum { get => Extended ? ExtendedXml.Number(Values, "min") : Number(Element.Element(C + "scaling"), "min"); set => Scale("min", value); }

    public double? Maximum { get => Extended ? ExtendedXml.Number(Values, "max") : Number(Element.Element(C + "scaling"), "max"); set => Scale("max", value); }

    void Scale(string name, double? value)
    {
        var text = value is { } given ? Charts.ChartXml.Text(Finite(given)) : null;
        Settle();
        if (Extended)
            Scaled(name, text);
        else
            chart.Change(() => Set(Scaling, name, text, Charts.ChartXml.Scaling));
    }

    /// <summary>The scale of the values of an axis of a newer kind; null for an axis of categories.</summary>
    XElement? Values => Element.Element(ExtendedXml.Cx + "valScaling");

    void Scaled(string name, string? text)
    {
        if (Values == null)
            throw new InvalidOperationException("Only an axis of values has a scale.");
        chart.Change(() => Values!.SetAttributeValue(name, text));
    }

    static double Finite(double value) => double.IsFinite(value) ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "An axis is scaled by numbers.");

    public double? MajorUnit { get => Extended ? ExtendedXml.Number(Values, "majorUnit") : Number(Element, "majorUnit"); set => Unit("majorUnit", value); }

    public double? MinorUnit { get => Extended ? ExtendedXml.Number(Values, "minorUnit") : Number(Element, "minorUnit"); set => Unit("minorUnit", value); }

    void Unit(string name, double? value)
    {
        if (value is not null and not > 0)
            throw new ArgumentOutOfRangeException(nameof(value), value, "The units of an axis are apart by more than nothing.");
        var text = value is { } unit ? Charts.ChartXml.Text(unit) : null;
        Settle();
        if (Extended)
            Scaled(name, text);
        else
            chart.Change(() => Set(Element, name, text, Axis));
    }

    /// <summary>The base of a logarithmic scale, 2 to 1000; null for an even one.</summary>
    public double? LogBase
    {
        get => Number(Element.Element(C + "scaling"), "logBase");
        set
        {
            if (value is < 2 or > 1000)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The base of a logarithmic scale lies between 2 and 1000.");
            chart.Classic("logarithmic scale");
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
                Change("reversed order", () =>
                {
                    Set(Scaling, "orientation", value ? "maxMin" : "minMax", Charts.ChartXml.Scaling);
                    Turn(Other);
                });
        }
    }

    /// <summary>Puts an axis at the side across from where it stands.</summary>
    internal static void Turn(XElement? axis)
    {
        if (axis != null)
            Set(axis, "axPos", Val(axis, "axPos") switch { "l" => "r", "r" => "l", "b" => "t", _ => "b" }, Axis);
    }

    /// <summary>The number format of the labels in the notation of files; null for that of the cells.</summary>
    public string? NumberFormat
    {
        get => chart.Extended ? ExtendedXml.FormatOf(Element.Element(ExtendedXml.Cx + "numFmt"), chart.Sheet.Workbook.Culture)
            : Element.Element(Element.Name.Namespace + "numFmt") is { } format && !SheetSections.Flag(format, "sourceLinked", false) ? (string?)format.Attribute("formatCode") : null;
        set => chart.Change(() =>
        {
            if (chart.Extended)
            {
                ExtendedXml.Put(Element, ExtendedXml.Format(value, chart.Sheet.Workbook.Culture), Pieces);
                return;
            }
            var format = SheetSections.Child(Element, "numFmt", Pieces);
            format.ReplaceAttributes(new XAttribute("formatCode", value ?? "General"), new XAttribute("sourceLinked", value == null ? "1" : "0"));
        });
    }

    /// <summary>Whether lines go through the chart at the axis' units.</summary>
    public bool GridLines { get => LinesOf("majorGridlines") != null; set => Grid("majorGridlines", value, 15); }

    public bool MinorGridLines { get => LinesOf("minorGridlines") != null; set => Grid("minorGridlines", value, 5); }

    XElement? LinesOf(string name) => Element.Element(Element.Name.Namespace + name);

    void Grid(string name, bool shown, int shade)
    {
        if (shown == (LinesOf(name) != null))
            return;
        chart.Change(() =>
        {
            if (!shown)
                LinesOf(name)!.Remove();
            else if (Extended)
                SheetSections.Child(Element, name, ExtendedXml.Axis);
            else
                Put(Element, chart.Made(ChartMarkup.Gridlines(name, shade)), Axis);
        });
    }

    /// <summary>The look of the grid lines at the axis' units.</summary>
    public ShapeLook GridLineLook => Lines("majorGridlines");

    public ShapeLook MinorGridLineLook => Lines("minorGridlines");

    ShapeLook Lines(string name) => new(() => LinesOf(name) ?? throw new InvalidOperationException("The axis has no such grid lines."), "spPr", change => chart.Change(change), 9525, ["spPr"]);

    static TickMarks Marks(string? value, TickMarks usual) => value switch { "none" => TickMarks.None, "out" => TickMarks.Outside, "in" => TickMarks.Inside, "cross" => TickMarks.Cross, _ => usual };

    static string Marks(TickMarks marks) => marks switch { TickMarks.Outside => "out", TickMarks.Inside => "in", TickMarks.Cross => "cross", _ => "none" };

    public TickMarks MajorTicks { get => MarksOf("majorTickMark"); set => MarksOf("majorTickMark", value); }

    public TickMarks MinorTicks { get => MarksOf("minorTickMark"); set => MarksOf("minorTickMark", value); }

    /// <summary>The newer kinds have no marks where they say nothing of them, the others marks across the axis, unless Excel 2007 wrote them: then large ones outside and no small ones.</summary>
    TickMarks MarksOf(string name) => Extended ? Marks((string?)Element.Element(ExtendedXml.Cx + (name + "s"))?.Attribute("type"), TickMarks.None) : Marks(Val(Element, name), !chart.Sheet.Workbook.Office2007 ? TickMarks.Cross : name == "majorTickMark" ? TickMarks.Outside : TickMarks.None);

    void MarksOf(string name, TickMarks marks) => chart.Change(() =>
    {
        if (Extended)
            ExtendedXml.Set(Element, name + "s", "type", Marks(marks), ExtendedXml.Axis);
        else
            Set(Element, name, Marks(marks), Axis);
    });

    /// <summary>Where the axis has its labels.</summary>
    public TickLabels Labels
    {
        get => Extended ? Element.Element(ExtendedXml.Cx + "tickLabels") != null ? TickLabels.NextTo : TickLabels.None
            : Val(Element, "tickLblPos") switch { "low" => TickLabels.Low, "high" => TickLabels.High, "none" => TickLabels.None, _ => TickLabels.NextTo };
        set
        {
            if (value is TickLabels.Low or TickLabels.High)
                chart.Classic("other side for the labels of its axes");
            chart.Change(() =>
            {
                if (!Extended)
                    Set(Element, "tickLblPos", value switch { TickLabels.Low => "low", TickLabels.High => "high", TickLabels.None => "none", _ => "nextTo" }, Axis);
                else if (value == TickLabels.None)
                    Element.Elements(ExtendedXml.Cx + "tickLabels").Remove();
                else
                    SheetSections.Child(Element, "tickLabels", ExtendedXml.Axis);
            });
        }
    }

    /// <summary>How many categories a label stands for, and a mark; null for what the room asks for.</summary>
    public int? LabelEvery { get => (int?)Number(Element, "tickLblSkip"); set => Every("tickLblSkip", value); }

    public int? MarkEvery { get => (int?)Number(Element, "tickMarkSkip"); set => Every("tickMarkSkip", value); }

    void Every(string name, int? value)
    {
        if (value is < 1 or > 31999)
            throw new ArgumentOutOfRangeException(nameof(value), value, "One label or mark in 1 to 31999.");
        Change("distance between labels or marks", () => Set(Element, name, value?.ToString(System.Globalization.CultureInfo.InvariantCulture), Axis));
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

    /// <summary>Whether the other axis crosses this one at its least value, however the values lie.</summary>
    internal bool CrossesAtMinimum
    {
        get => Val(Other, "crosses") == "min";
        set
        {
            if (value != CrossesAtMinimum)
                Cross(value ? "min" : null, null);
        }
    }

    void Cross(string? where, double? at)
    {
        chart.Classic("place to cross");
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
            chart.Classic("place to cross");
            // It is the value axis that says where it crosses the categories.
            var axis = Element.Name.LocalName == "valAx" ? Element : Other ?? throw new InvalidOperationException("No axis crosses this one.");
            chart.Change(() => Set(axis, "crossBetween", value ? "between" : "midCat", Axis));
        }
    }

    /// <summary>The look of the axis' line.</summary>
    public ShapeLook Look => new(() => Element, "spPr", change => chart.Change(change), 9525, Pieces) { Home = chart.Home };

    /// <summary>How the letters of the labels look.</summary>
    public ChartText Text => new(() => Element, change => chart.Change(change), Pieces);
}
