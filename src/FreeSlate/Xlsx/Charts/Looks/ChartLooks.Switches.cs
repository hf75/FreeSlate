using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

// What a style does to a chart beside its looks (measured): it puts a title, a legend or labels on or takes them off, hides an axis, and sets marks, lines and distances.

public sealed partial class Chart
{
    void Switch(int number)
    {
        string? Said(string name) => LookTable.Switch(name, number);
        if (Said("title") is { } title)
        {
            if (title == "off")
                Body.Elements(C + "title").Remove();
            else if (Body.Element(C + "title") == null)
                Put(Body, Made(ChartMarkup.Title()), ChartXml.Body);
            Set(Body, "autoTitleDeleted", title == "off", ChartXml.Body);
        }
        if (Body.Element(C + "legend") is { } legend)
        {
            if (Said("legend") == "off")
                legend.Remove();
            else if (Said("legend") is { } side)
            {
                // One moved by hand goes back to its side.
                legend.Elements(C + "layout").Remove();
                Set(legend, "legendPos", side, ChartXml.Legend);
                Set(legend, "overlay", false, ChartXml.Legend);
            }
        }
        else if (Said("legend+") is { } side)
            Put(Body, Made(ChartMarkup.Legend(side)), ChartXml.Body);
        if (Said("view") is { } view)
            See(view.Split(' '));
        if (Said("value") is { } value)
            SwitchAxes(number, value == "on");
        if (Said("cat.title") != null && AxisElement(false, false) is { } named && named.Element(C + "title") == null)
        {
            // One without a text of its own: programs say "Axis Title" there.
            var untold = Made(ChartMarkup.AxisTitle("", Val(named, "axPos") is "l" or "r"));
            untold.Elements(C + "tx").Remove();
            Put(named, untold, Axis);
        }
        foreach (var group in Plot.Elements().Where(e => e.Name.Namespace == C && ChartXml.Groups.Contains(e.Name.LocalName)).ToList())
        {
            SwitchLabels(group, number);
            SwitchGroup(group, Said);
        }
    }

    /// <summary>Turns a chart in three dimensions: from above, around, how deep it is, in perspective or not. Pies stay turned as they are.</summary>
    void See(string[] view)
    {
        if (Body.Element(C + "view3D") is not { } said || Plot.Element(C + "surfaceChart") != null)
            return;
        var order = ChartKinds.ViewOrder;
        Set(said, "rotX", view[0], order);
        if (Plot.Element(C + "pie3DChart") == null)
            Set(said, "rotY", view[1], order);
        Set(said, "depthPercent", view[2], order);
        Set(said, "rAngAx", view[3] == "square", order);
        Set(said, "perspective", view.ElementAtOrDefault(4), order);
    }

    void SwitchAxes(int number, bool values)
    {
        XElement?[] first = [AxisElement(false, false), AxisElement(true, false), Plot.Element(C + "serAx")];
        foreach (var axis in Plot.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToList())
        {
            // The x values of points have an axis of values too, which goes with the other one.
            var name = axis.Name.LocalName switch { "valAx" => "value", "serAx" => "series", _ => "cat" };
            // Some styles say nothing of the axis of depth.
            if (name == "series" && LookTable.Switch("series.marks", number) == null)
                continue;
            if (name == "value" || first.Contains(axis))
                Set(axis, "delete", name == "value" && !values, Axis);
            if (Flag(axis, "delete", false))
                axis.Elements().Where(e => e.Name == C + "spPr" || e.Name == C + "txPr").Remove();
            if (LookTable.Switch(name + ".marks", number) is { } marks)
            {
                Set(axis, "majorTickMark", marks == "none" ? "none" : "out", Axis);
                Set(axis, "minorTickMark", marks == "both" ? "out" : "none", Axis);
            }
            if (!first.Contains(axis))
                continue;
            foreach (var (lines, piece, shade) in new[] { (".grid", "majorGridlines", 15), (".fine", "minorGridlines", 5) })
            {
                if (LookTable.Switch(name + lines, number) is not { } shown || shown == "on" == (axis.Element(C + piece) != null))
                    continue;
                if (shown == "on")
                    Put(axis, Made(ChartMarkup.Gridlines(piece, shade)), Axis);
                else
                    axis.Elements(C + piece).Remove();
            }
        }
    }

    void SwitchGroup(XElement group, Func<string, string?> said)
    {
        var kind = group.Name.LocalName;
        void Setting(string setting, string name, params string[] kinds)
        {
            if (kinds.Contains(kind) && said(setting) is { } value)
                Set(group, name, value == "off" ? null : value, Group);
        }
        void Lines(string setting, string name, params string[] kinds)
        {
            if (!kinds.Contains(kind) || said(setting) is not { } shown || shown == "on" == (group.Element(C + name) != null))
                return;
            if (shown == "on")
                Put(group, Made(ChartMarkup.Gridlines(name, 35)), Group);
            else
                group.Elements(C + name).Remove();
        }
        Setting("gap", "gapWidth", "barChart", "bar3DChart", "ofPieChart");
        Setting("overlap", "overlap", "barChart");
        Setting("depth", "gapDepth", "bar3DChart", "area3DChart", "line3DChart");
        Setting("turn", "firstSliceAng", "doughnutChart");
        Setting("hole", "holeSize", "doughnutChart");
        if (group.Element(C + "upDownBars") is { } bars && said("gap") is { } gap)
            Set(bars, "gapWidth", gap, ["gapWidth", "upBars", "downBars"]);
        Lines("drop", "dropLines", "lineChart", "areaChart", "area3DChart", "line3DChart");
        Lines("high", "hiLowLines", "lineChart", "stockChart");
        Lines("link", "serLines", "barChart", "ofPieChart");
        if (said("markers") is not { } signs || kind is not ("lineChart" or "scatterChart" or "stockChart" or "radarChart") || Val(group, "radarStyle") == "filled")
            return;
        foreach (var series in group.Elements(C + "ser").ToList())
        {
            if (signs == "off")
                Put(series, new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "none"))), ChartXml.Series);
            else if (Val(series.Element(C + "marker"), "symbol") == "none")
                Put(series, new XElement(C + "marker"), ChartXml.Series);
        }
        if (kind == "lineChart")
            Set(group, "marker", signs == "on" ? "1" : null, Group);
        else if (signs == "on" && kind == "radarChart")
            Set(group, "radarStyle", "marker", Group);
    }

    // --- Labels ---------------------------------------------------------------------------------------------------------

    static readonly string[] shares = ["pieChart", "pie3DChart", "ofPieChart", "doughnutChart"];

    /// <summary>Where the labels of a group stand in a style; null where its kind does not know the place.</summary>
    static string? LabelPlace(XElement group, string? at) => group.Name.LocalName switch
    {
        "pieChart" or "pie3DChart" or "ofPieChart" => at,
        "barChart" => at == "outEnd" && Val(group, "grouping") is "stacked" or "percentStacked" ? null : at,
        "lineChart" or "scatterChart" or "bubbleChart" => at == "ctr" ? at : null,
        _ => null,
    };

    /// <summary>Where labels put on a group of the chart stand by its style; null where that says nothing of it.</summary>
    internal DataLabelPosition LabelPlaceIn(XElement group) =>
        HasLooks && LabelPlace(group, LookTable.Switch("labels.at", StyleNumber)) is { } at ? (DataLabelPosition)Array.IndexOf(ChartSeries.Places, at) : DataLabelPosition.Automatic;

    static readonly (string Name, string Word)[] shown = [("showVal", "value"), ("showCatName", "category"), ("showPercent", "percent")];

    void SwitchLabels(XElement group, int number)
    {
        if (LookTable.Switch("labels", number) is not { } said || group.Name.LocalName is "surfaceChart" or "surface3DChart")
            return;
        var (words, place, share) = (said.Split('+'), LabelPlace(group, LookTable.Switch("labels.at", number)), shares.Contains(group.Name.LocalName));
        var common = group.Element(C + "dLbls");
        if (said == "off")
        {
            group.Elements(C + "ser").Elements(C + "dLbls").Remove();
            if (common != null)
            {
                foreach (var (name, _) in shown)
                    Set(common, name, false, Labels);
                common.Elements(C + "dLblPos").Remove();
            }
            return;
        }
        foreach (var series in group.Elements(C + "ser").ToList())
        {
            if (series.Element(C + "dLbls") is { } had && !Flag(had, "delete", false))
            {
                Say(had, false);
                // Those of single points say the same, stand there too, and show again where they were taken away.
                foreach (var one in had.Elements(C + "dLbl").ToList())
                {
                    if (Flag(one, "delete", false) && words.Any(w => w != "percent" || share))
                        one.Remove();
                    else if (!Flag(one, "delete", false))
                    {
                        // One that was only moved is one of the others again.
                        var moved = one.Element(C + "layout") != null;
                        Say(one, false);
                        if (moved && one.Element(C + "layout") == null && one.Element(C + "txPr") == null && IsLike(one, had))
                            one.Remove();
                    }
                }
                continue;
            }
            var made = new ChartSeries(this, series).LabelAnew();
            Say(made, true);
            if (!share)
                Set(made, "showLeaderLines", false, Labels);
        }
        if (common != null)
            Say(common, true);

        void Say(XElement labels, bool anew)
        {
            var order = LookSource.OrderOf(labels);
            foreach (var (name, word) in shown)
            {
                var on = words.Contains(word) && (anew || share || word != "percent");
                // The styles of 2013 add what they show to what labels show already, those after them show that alone.
                if (on || anew || number > 353)
                    Set(labels, name, on, order);
            }
            if (number > 353 && !anew)
            {
                foreach (var name in new[] { "showLegendKey", "showSerName", "showBubbleSize" })
                    Set(labels, name, false, order);
            }
            if (place == null && !anew && number < 354)
                return;
            Set(labels, "dLblPos", place, order);
            if (place != null)
                labels.Elements(C + "layout").Remove();
        }
    }

    /// <summary>
    /// Says of the labels of a series whose points have a color each what every one looks like, where a style gives them or their letters the color of the point.
    /// </summary>
    /// <param name="series">The series.</param>
    /// <param name="number">The number of the style.</param>
    /// <param name="was">The looks the chart had before.</param>
    void Point(XElement series, int number, LookSource? was)
    {
        if (!Follows(number) || series.Element(C + "dLbls") is not { } labels || Flag(labels, "delete", false))
            return;
        for (var i = 0; i < Math.Min(LookPlaces.PointsOf(series), 1000); i++)
        {
            if (labels.Elements(C + "dLbl").Any(l => LookPlaces.IndexOf(l) == i))
                continue;
            var made = new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", i.ToString(CultureInfo.InvariantCulture))),
                labels.Elements().Where(e => e.Name.LocalName is "numFmt" or "spPr" or "txPr" or "dLblPos" or "showLegendKey" or "showVal" or "showCatName" or "showSerName" or "showPercent" or "showBubbleSize" or "separator")
                    .Select(e => new XElement(e)));
            // It looks as the others do until it gets the color of its point.
            made.AddAnnotation(labels.Annotation<FreshLooks>() ?? new FreshLooks { Letters = was?.Letters("dataLabel", labels)?.Letters });
            added = true;
            if (labels.Elements(C + "dLbl").LastOrDefault(l => LookPlaces.IndexOf(l) < i) is { } before)
                before.AddAfterSelf(made);
            else
                labels.AddFirst(made);
        }
    }

    /// <summary>Whether a style gives labels, or their letters, the color of what they stand at.</summary>
    static bool Follows(int number) => new[] { LookTable.Shape("dataLabel", number), LookTable.Letters("dataLabel", number) }
        .Any(look => look?.Split(' ').Any(w => w.StartsWith("ph", StringComparison.Ordinal)) == true);

    /// <summary>Whether the label of a single point says what the others of its series say, but for how its letters look.</summary>
    static bool IsLike(XElement one, XElement labels) =>
        one.Elements().All(e => e.Name.LocalName is "idx" or "extLst" or "txPr" || labels.Element(e.Name) is { } like && Dressing.Same(e, like)) && one.Elements(C + "extLst").Elements().All(e => (string?)e.Attribute("uri") == UniqueIds);

    /// <summary>
    /// Takes labels of single points away that say what the others say: all of them or none, for Excel does not know the style of a chart again where some points have labels of their own and others have not
    /// (measured), and none where the style tells each apart.
    /// </summary>
    /// <param name="number">The number of the style.</param>
    void Simplify(int number)
    {
        foreach (var labels in Root.Descendants(C + "dLbls").ToList())
        {
            if (Follows(number) && labels.Parent is { } series && LookPlaces.GroupOf(series) != null && LookPlaces.Varies(series))
                continue;
            var single = labels.Elements(C + "dLbl").ToList();
            if (single.TrueForAll(one => IsLike(one, labels) && (one.Element(C + "txPr") is not { } letters || Dressing.Same(letters, labels.Element(C + "txPr")))))
                single.Remove();
        }
    }

    /// <summary>The extension by which Excel numbers series and points for those who work on a chart together.</summary>
    const string UniqueIds = "{C3380CC4-5D6E-409C-BE32-E72D297353CC}";

    // --- The newer kinds ------------------------------------------------------------------------------------------------

    /// <summary>What a style does to a chart of the kinds of 2016: its looks are in the part beside it.</summary>
    void SwitchNewer(int number)
    {
        string? Said(string name) => LookTable.Switch(name, number);
        var cx = ExtendedXml.Cx;
        if (Said("title") == "off")
            Body.Elements(cx + "title").Remove();
        else if (Said("title") == "on" && Body.Element(cx + "title") == null)
            ExtendedXml.Put(Body, ExtendedXml.Parse(ExtendedMarkup.Title), ExtendedXml.Body);
        if ((Body.Element(cx + "legend") != null ? Said("legend") : Said("legend+")) is { } side)
            ExtendedCharts.SetLegend(Body, side switch { "off" => null, "t" => LegendPosition.Top, "b" => LegendPosition.Bottom, "tr" => LegendPosition.TopRight, _ => LegendPosition.Right });
        var (categories, values) = (AxisElement(false, false), AxisElement(true, false));
        if (categories?.Element(cx + "catScaling") is { } scaling && Said("gap") is { } gap)
            scaling.SetAttributeValue("gapWidth", (double.Parse(gap, CultureInfo.InvariantCulture) / 100).ToString(CultureInfo.InvariantCulture));
        if (categories != null && Said("cat.title") != null && categories.Element(cx + "title") == null)
            ExtendedXml.Put(categories, ExtendedXml.Parse("<cx:title/>"), ExtendedXml.Axis);
        if (values != null && Said("value") is { } visible)
            SheetSections.Flag(values, "hidden", visible == "off", false);
        foreach (var (axis, name) in new[] { (categories, "cat"), (values, "value") })
        {
            foreach (var (lines, piece) in new[] { (".grid", "majorGridlines"), (".fine", "minorGridlines") })
            {
                if (axis == null || Said(name + lines) is not { } shows)
                    continue;
                if (shows == "on")
                    SheetSections.Child(axis, piece, ExtendedXml.Axis);
                else
                    axis.Elements(cx + piece).Remove();
            }
        }
        foreach (var series in ExtendedXml.SeriesOf(Region).ToList())
        {
            var (labels, at) = (Said("labels"), Said("labels.at"));
            if (labels == "off")
                series.Elements(cx + "dataLabels").Remove();
            else if (labels != null)
            {
                if (series.Element(cx + "dataLabels") is not { } had)
                {
                    ExtendedXml.Put(series, had = ExtendedXml.Parse(ExtendedMarkup.Labels(at, false)), ExtendedXml.Series);
                    had.Element(cx + "visibility")!.SetAttributeValue("categoryName", labels.Contains("category", StringComparison.Ordinal) ? "1" : "0");
                    had.Element(cx + "visibility")!.SetAttributeValue("value", labels.Contains("value", StringComparison.Ordinal) ? "1" : "0");
                }
                had.SetAttributeValue("pos", at);
            }
            var kind = (string?)series.Attribute("layoutId");
            foreach (var (what, of, name, on) in new[]
                     {
                         ("connectors", "waterfall", "connectorLines", "on"), ("mean", "boxWhisker", "meanLine", "line"), ("mean", "boxWhisker", "meanMarker", "line"),
                     })
            {
                if (kind != of || Said(what) is not { } told || name == "meanLine" && told == "none")
                    continue;
                var layout = SheetSections.Child(series, "layoutPr", ExtendedXml.Series);
                if (layout.Element(cx + "visibility") is not { } visibility)
                {
                    visibility = new XElement(cx + "visibility");
                    if (layout.Element(cx + "parentLabelLayout") is { } first)
                        first.AddAfterSelf(visibility);
                    else
                        layout.AddFirst(visibility);
                }
                visibility.SetAttributeValue(name, told == on ? "1" : "0");
            }
            if (kind == "treemap" && Said("parents") is { } parents && series.Element(cx + "layoutPr")?.Element(cx + "parentLabelLayout") is { } bands)
                bands.SetAttributeValue("val", parents);
        }
    }
}
