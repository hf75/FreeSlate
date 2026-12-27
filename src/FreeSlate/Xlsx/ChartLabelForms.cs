using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

public sealed partial class ChartSeries
{
    static readonly XNamespace Drawn2012 = ChartExtensions.C15;

    /// <summary>
    /// The outline of the labels as DrawingML names it: "wedgeRectCallout", "ellipse", "roundRect" and so on; null for the plain box of
    /// new ones. The outline shows once the labels have a fill or a line (<see cref="LabelLook"/>). It is as large as its text needs, and
    /// the tail of a callout points at what the label belongs to. Points whose labels have looks of their own keep theirs
    /// (<see cref="ChartPoint.LabelOutline"/>).
    /// </summary>
    /// <exception cref="ArgumentException">The name is none of a shape.</exception>
    /// <exception cref="InvalidOperationException">The series has no labels, or the chart is of one of the kinds since 2016.</exception>
    public string? LabelOutline { get => OutlineOf(LabelForm(-1)); set => LabelForm(-1, value); }

    static string? OutlineOf(XElement? form) => (string?)form?.Attribute("prst");

    /// <summary>The outline of the labels of all points, or of that of one (from 0), which has that of all where it says nothing of its looks.</summary>
    internal XElement? LabelForm(int index)
    {
        if (Extended)
            return null;
        var own = index < 0 ? null : OneLabel(index);
        var said = own != null && (own.Element(C + "spPr") != null || ChartExtensions.Find(own, "spPr") != null) ? own : LabelElement;
        return ChartExtensions.Find(said, "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");
    }

    /// <summary>Gives them another outline, with the proportions it has at first.</summary>
    internal void LabelForm(int index, string? preset)
    {
        chart.Classic("labels in the form of shapes");
        if (preset != null && PresetGeometries.Get(preset) == null)
            throw new ArgumentException($"There is no shape called \"{preset}\".", nameof(preset));
        chart.Change(() =>
        {
            var label = index < 0 ? LabelElement : LookedLabel(index);
            if (preset == null)
            {
                ChartExtensions.Remove(label, "spPr");
                return;
            }
            var look = ChartExtensions.Find(label, "spPr") ?? ChartExtensions.PutLabel(label, new XElement(Drawn2012 + "spPr"));
            look.Elements().Where(e => e.Name.LocalName is "prstGeom" or "custGeom").ToList().ForEach(e => e.Remove());
            look.AddFirst(new XElement(A + "prstGeom", new XAttribute("prst", preset), new XElement(A + "avLst")));
        });
    }

    /// <summary>Changes one of the proportions of their outline (from 0), as macros number them.</summary>
    internal void AdjustLabel(int index, int place, double value) => chart.Change(() =>
    {
        if (index >= 0)
            LookedLabel(index);
        if (LabelForm(index) is { } form)
            ShapeOutline.Adjust(form, place, value);
    });
}

public sealed partial class ChartPoint
{
    /// <summary>The outline of the point's label (see <see cref="ChartSeries.LabelOutline"/>): one of its own, or that of the series' labels.</summary>
    public string? LabelOutline { get => (string?)series.LabelForm(Index)?.Attribute("prst"); set => series.LabelForm(Index, value); }
}
