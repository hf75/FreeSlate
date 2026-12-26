using System.Text;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The buttons a chart of a pivot table has for the table's fields (catalog: chart.pivot). The chart's own part tells which kinds of
/// them are shown, but not the fields: who draws it lays them on the root of the part as an annotation.
/// </summary>
sealed class FieldButtons
{
    /// <param name="Text">The field's caption.</param>
    /// <param name="Field">Its place among those of its kind.</param>
    /// <param name="Opens">Whether a list of items opens from it; the button is wider then.</param>
    public readonly record struct Button(string Text, int Field, bool Opens);

    public IReadOnlyList<Button> Filters { get; init; } = [];
    public IReadOnlyList<Button> Values { get; init; } = [];
    public IReadOnlyList<Button> Axis { get; init; } = [];
    public IReadOnlyList<Button> Series { get; init; } = [];

    /// <summary>Whether those of the fields on the axis are shown, and those of the fields that make the series.</summary>
    public bool ShowsAxis { get; init; } = true;
    public bool ShowsSeries { get; init; } = true;
}

// Measured on Excel's own prints of 40 charts of pivot tables (xlsx/print/k-pivots, k-pivots2), within 0.4 pt.
public sealed partial class ChartRenderer
{
    const double ButtonHigh = 13.78;          // 18.4 px
    const double ButtonRow = ButtonHigh + 6;  // what a row of them takes of the chart
    const double ButtonBeside = 0.54;         // from the edge of a legend to the buttons above it

    enum ButtonZone
    {
        Axis = 1,
        Series,
        Filters,
        Values,
    }

    FieldButtons? buttons;

    /// <summary>What the rows of buttons take of the chart above and below, and those of the axis of bars at the left.</summary>
    double above, below, beside;

    /// <summary>How low what is laid out may reach: the lower edge of the chart, or the row of buttons there.</summary>
    double Floor => height - below;

    bool Round => model.Groups.TrueForAll(g => g.IsPie);

    bool Lying => model.Groups.FirstOrDefault() is { } first && first.Type.StartsWith("bar", StringComparison.Ordinal) && ChartModel.Val(first.Element, "barDir") == "bar";

    /// <summary>
    /// Makes room for the buttons: filters above, the data fields in a row beneath, the fields on the axis below, or at the left of bars
    /// one above another. In pies, which list the items on the axis in their legend, these stand above it, and the fields that make the
    /// series below; there is room for that row where two fields stand on the axis, too, whether shown or not.
    /// </summary>
    void PlaceButtons()
    {
        (above, below, beside) = (0, 0, 0);
        buttons = model.ChartSpace.Annotation<FieldButtons>();
        if (buttons == null)
            return;
        above = ((buttons.Filters.Count > 0 ? 1 : 0) + (buttons.Values.Count > 0 ? 1 : 0)) * ButtonRow;
        var axis = buttons.ShowsAxis && buttons.Axis.Count > 0;
        if (Round ? buttons.ShowsSeries && buttons.Series.Count > 0 || buttons.Axis.Count > 1 : axis && !Lying)
            below = ButtonRow;
        if (axis && !Round && Lying)
            beside = 6 + buttons.Axis.Max(ButtonWide);
    }

    /// <summary>The fields whose buttons stand above the legend.</summary>
    IReadOnlyList<FieldButtons.Button> InLegend => buttons == null ? [] : Round ? buttons.ShowsAxis ? buttons.Axis : [] : buttons.ShowsSeries ? buttons.Series : [];

    /// <summary>How high the buttons above a legend at the side stand.</summary>
    double Stack => InLegend.Count * ButtonHigh;

    /// <summary>The letters on a button: smaller beside pies.</summary>
    TextStyle ButtonLetters(double size) => text.ChartStyle([new XElement(Ns.A + "defRPr", new XAttribute("sz", (int)(size * 100)),
        new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", "000000"))))]);

    /// <summary>A button is as wide as its text at 10 pt, in whole pixels, with room for an arrow where it opens a list.</summary>
    double ButtonWide(FieldButtons.Button button) => (Math.Round(Width(button.Text, ButtonLetters(10)) / 0.75) + (button.Opens ? 19 : 5)) * 0.75;

    /// <summary>Where a legend at the side and the buttons above it stand: both together in the middle of the room.</summary>
    (double Left, double Top) BesideButtons(LegendLayout layout, double top, double wide, double high)
    {
        var stack = Stack;
        var at = layout.Position == "tr" ? top + (layout.Beside ? 2 : 1) * EdgeGap + stack : top + (Floor - top - high - stack) / 2 + stack + (stack > 0 ? 0.35 : 0);
        return (layout.Position == "l" ? beside + EdgeGap + (stack > 0 ? 0.21 : 0) : width - EdgeGap - wide - (stack > 0 ? 1.32 : 0), at);
    }

    /// <summary>The room a legend takes with the buttons above it.</summary>
    Box? WithButtons(LegendLayout layout, Box box) => InLegend.Count == 0 ? null
        : layout.Position is "t" or "b" ? new Box(box.X, box.Y - ButtonHigh, box.W, box.H + ButtonHigh)
        : new Box(box.X, box.Y - Stack, box.W + (layout.Position == "l" ? 1.4 : 0), box.H + Stack);

    /// <summary>All buttons: white boxes with a grey line, the text at their left edge on their foot.</summary>
    string DrawButtons(LegendLayout? legend)
    {
        if (buttons == null)
            return "";
        var svg = new StringBuilder();
        var letters = ButtonLetters(Round ? 9 : 10);
        void Draw(FieldButtons.Button button, ButtonZone zone, double x, double y, double wide)
        {
            svg.Append(Mark(ChartPartKind.FieldButton, $"<rect x=\"{Px(x)}\" y=\"{Px(y)}\" width=\"{Px(wide)}\" height=\"{Px(ButtonHigh)}\" fill=\"#fff\" stroke=\"#d9d9d9\" stroke-width=\"1\"/>"
                + Written(button.Text, letters, x, y + ButtonHigh - (LineHeight(letters) - Ascent(letters))), new Box(x, y, wide, ButtonHigh), (int)zone, button.Field));
        }
        // Beside one another, as much narrower as it takes to leave 40 pt of the chart free.
        void Row(IReadOnlyList<FieldButtons.Button> shown, ButtonZone zone, double x, double y)
        {
            var wides = shown.Select(ButtonWide).ToList();
            var share = Math.Min(1, Math.Max(0, width - 40) / Math.Max(1, wides.Sum()));
            for (var i = 0; i < shown.Count; i++)
            {
                Draw(shown[i], zone, x, y, wides[i] * share);
                x += wides[i] * share;
            }
        }
        Row(buttons.Filters, ButtonZone.Filters, 4, EdgeGap);
        Row(buttons.Values, ButtonZone.Values, 8, EdgeGap + (buttons.Filters.Count > 0 ? ButtonRow : 0));
        if (beside > 0)
        {
            var count = buttons.Axis.Count;
            for (var i = 0; i < count; i++)
                Draw(buttons.Axis[i], ButtonZone.Axis, EdgeGap, (above + height - count * ButtonHigh) / 2 - (count > 1 ? 6 : 0) + i * ButtonHigh, beside - 6);
        }
        else if (Round ? buttons.ShowsSeries : buttons.ShowsAxis)
            Row(Round ? buttons.Series : buttons.Axis, Round ? ButtonZone.Series : ButtonZone.Axis, 8, height - ButtonRow);
        if (legend != null && InLegend is { Count: > 0 } own)
        {
            var zone = Round ? ButtonZone.Axis : ButtonZone.Series;
            if (legend.Position is "t" or "b")
                Row(own, zone, legend.Box.X + ButtonBeside, legend.Box.Y - ButtonHigh);
            else
            {
                for (var i = 0; i < own.Count; i++)
                    Draw(own[i], zone, legend.Box.X + ButtonBeside, legend.Box.Y - (own.Count - i) * ButtonHigh, legend.Box.W);
            }
        }
        return svg.ToString();
    }
}
