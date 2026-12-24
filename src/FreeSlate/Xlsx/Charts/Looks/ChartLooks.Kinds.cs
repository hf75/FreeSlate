using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

// What a series keeps of its looks when it becomes one of another kind: Excel holds each setting by itself, and shows those the new kind has (measured).

public sealed partial class Chart
{
    /// <summary>Hands what somebody changed of a series' looks on to the series it becomes: its fill, its line, its effects, its signs, those of single points.</summary>
    /// <param name="old">The series, still in the chart.</param>
    /// <param name="made">The series it becomes, in the looks new ones of its kind have.</param>
    /// <param name="target">A group of the new kind.</param>
    internal void HandOn(XElement old, XElement made, XElement target)
    {
        if (IsPlain || LookPlaces.GroupOf(old) is not { } group || LookSource.PieceOf(old) is not { } from)
            return;
        var was = (HasLooks ? Source() : null) ?? Source(LookTable.Usual(KindOf(group)), ColorScheme)!;
        var to = LookSource.OfSeries(target);
        // Lines have no fill, and some points no line between them.
        var (filled, lined) = (to is not ("dataPointLine" or "dataPointWireframe"), !IsUnlined(made, target) && !IsUnlined(old, group));
        XElement? Own(XElement piece) => Dressing.Own(piece.Element(C + "spPr"), was.Shape(from, piece), filled, lined);
        var whole = Own(old);
        var points = old.Elements(C + "dPt").GroupBy(LookPlaces.IndexOf).ToDictionary(p => p.Key, p => p.First());
        var all = made.Elements(C + "dPt").ToList();
        if (all.Count > 0)
        {
            foreach (var point in all)
            {
                var had = points.GetValueOrDefault(LookPlaces.IndexOf(point));
                Give(point, to, had?.Element(C + "spPr") == null ? whole : Own(had) ?? (LookPlaces.Varies(old) ? null : whole));
                if (had?.Element(C + "explosion") is { } away)
                    Put(point, new XElement(away), ChartXml.Point);
            }
            if (whole != null)
                Put(made, new XElement(whole), ChartXml.Series);
        }
        else
        {
            Give(made, to, whole);
            foreach (var (index, point) in points.OrderByDescending(p => p.Key))
            {
                if (Own(point) is not { } own || Dressing.Same(own, whole) || made.Element(C + "spPr") is not { } looks)
                    continue;
                var one = new XElement(C + "dPt", new XElement(C + "idx", new XAttribute("val", index.ToString(CultureInfo.InvariantCulture))),
                    target.Name.LocalName is "barChart" or "bar3DChart" or "bubbleChart" ? new XElement(C + "invertIfNegative", new XAttribute("val", "0")) : null, new XElement(C + "bubble3D", new XAttribute("val", "0")), new XElement(looks));
                Put(made, one, ChartXml.Series);
                if (made.Annotation<FreshLooks>() is { } fresh)
                    one.AddAnnotation(new FreshLooks { Shape = fresh.Shape });
                Give(one, to, own);
            }
        }
        if (old.Element(C + "marker") is { } sign && made.Element(C + "marker") is { } marker && Val(marker, "symbol") != "none")
        {
            if (was.Marker(sign) is var (symbol, size) && Val(sign, "symbol") is { } shape && shape != (symbol ?? "circle") && target.Name.LocalName != "stockChart" && (shape != "none" || Signs(group)))
            {
                Set(marker, "symbol", shape, ChartXml.Marker);
                if (shape == "none")
                    marker.Elements().Where(e => e.Name.LocalName != "symbol").Remove();
            }
            if (Val(marker, "symbol") != "none")
            {
                if (Val(sign, "size") is { } large && large != (size ?? "5") && target.Name.LocalName != "stockChart")
                    Set(marker, "size", large, ChartXml.Marker);
                Give(marker, "dataPointMarker", Dressing.Own(sign.Element(C + "spPr"), was.Shape("dataPointMarker", sign), true, true));
            }
        }
        if (group.Name.LocalName is "lineChart" or "stockChart" && target.Name.LocalName is "lineChart" or "stockChart" && old.Element(C + "smooth") is { } smooth)
            Put(made, new XElement(smooth), ChartXml.Series);

        static void Give(XElement piece, string name, XElement? own)
        {
            if (own == null || piece.Element(C + "spPr") is not { } usual)
                return;
            usual.ReplaceWith(new XElement(own));
            Dressing.Shape(piece, null, usual, LookSource.IsSolid(name));
        }

        // Whether the points of a group have signs of themselves.
        static bool Signs(XElement group) => group.Name.LocalName == "scatterChart" || Flag(group, "marker", false);

        // Whether no line joins the points of a series because its kind has none.
        static bool IsUnlined(XElement series, XElement group) => group.Name.LocalName is "scatterChart" or "stockChart" && series.Element(C + "spPr")?.Element(A + "ln")?.Element(A + "noFill") != null;
    }

    /// <summary>Gives a new chart the settings ones have no style has set, for one that is not usual to begin with.</summary>
    internal void Bare()
    {
        if (!Extended && Kind is not (ChartKind.PieOfPie or ChartKind.BarOfPie))
            Change(() => ChartMarkup.Barely(Root));
    }

    /// <summary>What the chart's style says of a setting; null for nothing, and for a chart without a style.</summary>
    internal string? Said(string setting) => HasLooks ? LookTable.Switch(setting, StyleNumber) : null;
}
