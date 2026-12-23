using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Charts;

using static ExtendedXml;

/// <summary>
/// The labels of single points of the newer kinds, as Excel writes them: one that is hidden is named by
/// <c>cx:dataLabelHidden</c>, one that says or looks something else has a <c>cx:dataLabel</c> with what is different alone
/// (measured: <c>pos="ctr"</c> for a place, <c>cx:visibility</c> for what it shows, <c>cx:spPr</c> for a fill); what it does
/// not say it takes from the labels of the series.
/// </summary>
static class ExtendedLabels
{
    static readonly XNamespace A = ChartMarkup.A;

    static readonly DataLabels Nothing = new() { Value = false };

    static int? Index(XElement label) => SheetSections.Number(label, "idx") is { } number and >= 0 and < 1 << 24 ? (int)number : null;

    static IEnumerable<XElement> Named(XElement series, string name, int index) => series.Element(Cx + "dataLabels")?.Elements(Cx + name).Where(l => Index(l) == index) ?? [];

    /// <summary>The label of a point where it has a piece of its own; null where it is one of the series' in that.</summary>
    public static XElement? Own(XElement series, int index, string piece) => Named(series, "dataLabel", index).FirstOrDefault(l => l.Element(Cx + piece) != null);

    /// <summary>What the label of a point says; null for a point without one.</summary>
    public static DataLabels? Of(XElement series, int index, Culture culture) =>
        Named(series, "dataLabelHidden", index).Any() ? null : ExtendedCharts.Labels(series, culture, Named(series, "dataLabel", index).FirstOrDefault());

    /// <summary>Makes the label of a point one of its own, in the order of the points; a hidden one shows again.</summary>
    static XElement Make(XElement series, int index)
    {
        if (series.Element(Cx + "dataLabels") is not { } all)
        {
            // Those of the others show nothing (measured).
            all = new XElement(Cx + "dataLabels", Visibility(Nothing));
            Put(series, all, Series);
        }
        Named(series, "dataLabelHidden", index).ToList().ForEach(l => l.Remove());
        return Named(series, "dataLabel", index).FirstOrDefault() ?? Add(all, "dataLabel", index);
    }

    static XElement Add(XElement all, string name, int index)
    {
        var made = new XElement(Cx + name, new XAttribute("idx", index.ToString(CultureInfo.InvariantCulture)));
        if (all.Elements(Cx + name).LastOrDefault(l => Index(l) < index) is { } before)
            before.AddAfterSelf(made);
        else if (all.Elements(Cx + name).FirstOrDefault() is { } after)
            after.AddBeforeSelf(made);
        else
            Put(all, made, ExtendedXml.Labels);
        return made;
    }

    static XElement Visibility(DataLabels shown) => new(Cx + "visibility",
        new XAttribute("seriesName", shown.Series ? "1" : "0"), new XAttribute("categoryName", shown.Category ? "1" : "0"), new XAttribute("value", shown.Value ? "1" : "0"));

    /// <summary>Says what the label of a point shows, by what differs from what it showed so far; null hides it.</summary>
    public static void Set(XElement series, int index, DataLabels? label, Culture culture)
    {
        if (label is not { } said || !(said.Value || said.Category || said.Series))
        {
            if (series.Element(Cx + "dataLabels") is not { } all)
                return;
            Named(series, "dataLabel", index).ToList().ForEach(l => l.Remove());
            if (!Named(series, "dataLabelHidden", index).Any())
                Add(all, "dataLabelHidden", index);
            return;
        }
        var one = Make(series, index);
        var now = ExtendedCharts.Labels(series, culture, one) ?? Nothing;
        if (said.Position != now.Position)
            one.SetAttributeValue("pos", said.Position == DataLabelPosition.Automatic ? null : ChartSeries.Places[(int)said.Position]);
        if ((said.Value, said.Category, said.Series) != (now.Value, now.Category, now.Series))
            Put(one, Visibility(said), ExtendedXml.Labels);
        if (said.NumberFormat != now.NumberFormat)
            Put(one, Format(said.NumberFormat, culture), ExtendedXml.Labels);
        if (said.Separator != now.Separator)
        {
            one.Elements(Cx + "separator").Remove();
            if (said.Separator is { } between)
                Put(one, new XElement(Cx + "separator", between), ExtendedXml.Labels);
        }
        if (!one.HasElements && one.Attribute("pos") == null)
            one.Remove();
    }

    /// <summary>
    /// Gives the label of a point letters (<c>txPr</c>) or a box (<c>spPr</c>) of its own, which begin as those of all. Letters
    /// come with a text: Excel leaves a label of a treemap or a sunburst out where they have none, and shows what the label
    /// says whatever the text is (measured).
    /// </summary>
    public static void Looked(XElement series, int index, string piece)
    {
        var one = Make(series, index);
        if (one.Element(Cx + piece) != null)
            return;
        var letters = piece == "txPr";
        var made = series.Element(Cx + "dataLabels")!.Element(Cx + piece) is { } usual ? new XElement(usual)
            : new XElement(Cx + piece, letters ? new object[] { ExtendedMarkup.TextBody(), new XElement(A + "lstStyle") } : null);
        if (letters)
        {
            var line = made.Element(A + "p");
            if (line == null)
                made.Add(line = new XElement(A + "p", new XElement(A + "pPr", new XElement(A + "defRPr"))));
            if (line.Element(A + "r") == null)
            {
                var end = line.Element(A + "endParaRPr");
                end?.Remove();
                line.Add(new XElement(A + "r", new XElement(A + "rPr", end == null ? new XAttribute("lang", "en-US") : end.Attributes(), end?.Elements()), new XElement(A + "t", " ")));
            }
        }
        Put(one, made, ExtendedXml.Labels);
    }
}
