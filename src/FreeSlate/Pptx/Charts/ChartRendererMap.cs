using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Region maps of Office 2016 charts (layoutId regionMap, catalog: chart.ex) drawn from the geography cached in the
/// chart (see <see cref="GeoCache"/>): supports all four MS-ODRAWXML map projections (Robinson, Mercator, Miller and
/// Albers Equal-Area Conic), sequential 2-color and diverging 3-color cx:valueColors / cx:valueColorPositions scales,
/// categorical colorStr palettes, region-to-data matching via entityId / geoLocationQueryResults / inline clear cache
/// (keeping binary caches without location queries uniformly gray like PowerPoint), viewedRegionType dataOnly zoom,
/// all legend positions (r, l, t, b), map region labels (none, bestFitOnly, showAll) and map attribution/credits.
/// </summary>
public sealed partial class ChartRenderer
{
    // Robinson's projection by its 5° table of parallel lengths and distances from the equator, 1.5 % wider than
    // defined (measured: PowerPoint's world maps are, at every chart size).
    static readonly double[] RobinsonLength = [1.0000, 0.9986, 0.9954, 0.9900, 0.9822, 0.9730, 0.9600, 0.9427, 0.9216, 0.8962, 0.8679, 0.8350, 0.7986, 0.7597, 0.7186, 0.6732, 0.6213, 0.5722, 0.5322];
    static readonly double[] RobinsonDepth = [0.0000, 0.0620, 0.1240, 0.1860, 0.2480, 0.3100, 0.3720, 0.4340, 0.4958, 0.5571, 0.6176, 0.6769, 0.7346, 0.7903, 0.8435, 0.8936, 0.9394, 0.9761, 1.0000];
    const double RobinsonWidth = 0.8487 * 1.015;

    static (double X, double Y) Robinson(double latitude, double longitude)
    {
        var a = Math.Min(Math.Abs(latitude), 90) / 5;
        var i = Math.Min((int)a, 17);
        var t = a - i;
        var length = RobinsonLength[i] + (RobinsonLength[i + 1] - RobinsonLength[i]) * t;
        var depth = RobinsonDepth[i] + (RobinsonDepth[i + 1] - RobinsonDepth[i]) * t;
        return (RobinsonWidth * length * longitude * Math.PI / 180, 1.3523 * depth * Math.Sign(latitude));
    }

    static (double X, double Y) Mercator(double latitude, double longitude)
    {
        var phi = Math.Clamp(latitude, -85, 85) * Math.PI / 180;
        return (longitude * Math.PI / 180, Math.Log(Math.Tan(Math.PI / 4 + phi / 2)));
    }

    static (double X, double Y) Miller(double latitude, double longitude)
    {
        var phi = Math.Clamp(latitude, -89, 89) * Math.PI / 180;
        return (longitude * Math.PI / 180, 1.25 * Math.Log(Math.Tan(Math.PI / 4 + 0.4 * phi)));
    }

    /// <summary>Albers Equal-Area Conic projection fitted to the regions' latitude/longitude bounds.</summary>
    static Func<double, double, (double X, double Y)> CreateAlbers(double minLat, double maxLat, double minLon, double maxLon)
    {
        var span = Math.Max(1.0, maxLat - minLat);
        var phi1 = Math.Clamp(minLat + span / 6.0, -80, 80) * Math.PI / 180;
        var phi2 = Math.Clamp(maxLat - span / 6.0, -80, 80) * Math.PI / 180;
        var phi0 = Math.Clamp((minLat + maxLat) / 2.0, -80, 80) * Math.PI / 180;
        var lon0 = (minLon + maxLon) / 2.0 * Math.PI / 180;
        var n = 0.5 * (Math.Sin(phi1) + Math.Sin(phi2));
        if (Math.Abs(n) < 1e-4)
            return Mercator;
        var cos1 = Math.Cos(phi1);
        var c = cos1 * cos1 + 2 * n * Math.Sin(phi1);
        var rho0 = Math.Sqrt(Math.Max(0, c - 2 * n * Math.Sin(phi0))) / n;
        return (lat, lon) =>
        {
            var phi = Math.Clamp(lat, -89, 89) * Math.PI / 180;
            var theta = n * (lon * Math.PI / 180 - lon0);
            var rho = Math.Sqrt(Math.Max(0, c - 2 * n * Math.Sin(phi))) / n;
            return (rho * Math.Sin(theta), rho0 - rho * Math.Cos(theta));
        };
    }

    // Measured on world maps from 300 to 900 pt wide: the legend 5.7 pt inside the chart's right margin, the map fitted
    // into the room left of it less 10 pt, 3.2 % of that room's width kept free on the left; the color bar 6.75 by
    // 63.75 pt (0.75 pt inside the legend column), a font size below the legend's name, its labels 4.5 pt beside it;
    // credits in 6 pt.
    const double MapLegendInset = 5.7, MapLegendGap = 10, MapLeftShare = 0.032, ScaleBarWidth = 6.75, ScaleBarHeight = 63.75,
        ScaleLabelGap = 4.5, CreditSize = 6;

    /// <summary>A 2-stop sequential or 3-stop diverging color scale defined by cx:valueColors and cx:valueColorPositions.</summary>
    sealed class ValueColorScale
    {
        public required RgbColor MinColor { get; init; }
        public RgbColor? MidColor { get; init; }
        public required RgbColor MaxColor { get; init; }
        public required double MinVal { get; init; }
        public double? MidVal { get; init; }
        public required double MaxVal { get; init; }
        public bool IsDiverging => MidColor != null && MidVal != null;

        public RgbColor Map(double value)
        {
            if (MaxVal <= MinVal)
                return MaxColor;
            if (IsDiverging && MidVal is { } mid && MidColor is { } midClr)
            {
                if (value <= mid)
                {
                    var t = mid <= MinVal ? 1.0 : Math.Clamp((value - MinVal) / (mid - MinVal), 0, 1);
                    return RgbColor.Mix(MinColor.ToLinear(slides: true), midClr.ToLinear(slides: true), t).FromLinear(slides: true);
                }
                var t2 = MaxVal <= mid ? 1.0 : Math.Clamp((value - mid) / (MaxVal - mid), 0, 1);
                return RgbColor.Mix(midClr.ToLinear(slides: true), MaxColor.ToLinear(slides: true), t2).FromLinear(slides: true);
            }
            var ratio = Math.Clamp((value - MinVal) / (MaxVal - MinVal), 0, 1);
            return RgbColor.Mix(MinColor.ToLinear(slides: true), MaxColor.ToLinear(slides: true), ratio).FromLinear(slides: true);
        }
    }

    /// <summary>Reads a 2- or 3-color value scale from cx:valueColors / cx:valueColorPositions, falling back to Office's theme accent1 ramp.</summary>
    ValueColorScale ReadValueColorScale(ExSeries series, List<double> values)
    {
        var (defaultTop, defaultBottom) = ScaleColors();
        var dataMin = values.Count > 0 ? values.Min() : 0;
        var dataMax = values.Count > 0 ? values.Max() : 1;

        RgbColor? ReadStopColor(XElement? holder) =>
            holder?.Elements().FirstOrDefault() is { } clr ? colors.Resolve(clr) : null;

        var vc = series.Element.Element(Cx + "valueColors");
        var minColor = ReadStopColor(vc?.Element(Cx + "minColor")) ?? defaultBottom;
        var maxColor = ReadStopColor(vc?.Element(Cx + "maxColor")) ?? defaultTop;
        var midColor = ReadStopColor(vc?.Element(Cx + "midColor"));

        var positions = series.Element.Element(Cx + "valueColorPositions");
        var count = (int?)positions?.Attribute("count") ?? (midColor != null ? 3 : 2);
        var diverging = count >= 3 || midColor != null;
        if (diverging && midColor == null)
            midColor = RgbColor.White;

        double ResolvePos(XElement? pos, double extreme)
        {
            if (pos == null || pos.Element(Cx + "extremeValue") != null)
                return extreme;
            if (pos.Element(Cx + "number") is { } num
                && double.TryParse((string?)num.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var nv))
                return nv;
            if (pos.Element(Cx + "percent") is { } pct
                && double.TryParse((string?)pct.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var pv))
                return dataMin + (dataMax - dataMin) * (pv / 100.0);
            return extreme;
        }

        // The schema calls them min, mid and max, the files Office writes minPosition and so on.
        XElement? Position(string name) => positions?.Element(Cx + (name + "Position")) ?? positions?.Element(Cx + name);
        var minVal = ResolvePos(Position("min"), dataMin);
        var maxVal = ResolvePos(Position("max"), dataMax);
        double? midVal = diverging ? ResolvePos(Position("mid"), (minVal + maxVal) / 2.0) : null;

        return new ValueColorScale
        {
            MinColor = minColor,
            MidColor = diverging ? midColor : null,
            MaxColor = maxColor,
            MinVal = minVal,
            MidVal = midVal,
            MaxVal = maxVal,
        };
    }

    void FrameRegionMap(ChartExModel chart, ExSeries series, ExData data)
    {
        var geography = series.LayoutProperties?.Element(Cx + "geography");
        var cache = GeoCache.Read(geography);
        exPlot = outer => RegionMap(series, data, geography, cache, outer);
    }

    string RegionMap(ExSeries series, ExData data, XElement? geography, GeoCache? cache, Box outer)
    {
        var svg = new StringBuilder();
        var style = Style(ex?.Legend?.Element(Cx + "txPr") is { } lt ? new XElement(Ns.C + "txPr", lt.Elements()) : null, "legend");
        var lineHeight = LineHeight(style);
        var values = data.Values.Where(v => v != null).Select(v => v!.Value).ToList();
        var format = data.Format;
        var categorical = data.ColorCategories.Any(c => !string.IsNullOrEmpty(c)) && values.Count == 0;
        var categories = categorical ? data.ColorCategories.Where(c => !string.IsNullOrEmpty(c)).Distinct().ToList() : [];
        var scale = !categorical ? ReadValueColorScale(series, values) : null;

        // Match cached regions to data points when entityId, geoLocationQueryResults, or an inline clear cache is present.
        // Binary Bing caches without location query results (like PowerPoint's chartex-map*.pptx) remain gray like PowerPoint.
        var regionToPoint = new Dictionary<GeoCache.Region, int>();
        if (cache is { Regions.Count: > 0 })
        {
            var canMatch = data.EntityIds.Any(id => !string.IsNullOrEmpty(id)) || cache.HasLocationQueries || cache.IsClearCache;
            if (canMatch)
            {
                for (var i = 0; i < data.Count; i++)
                {
                    var cat = data.Levels.Count > 0 && i < data.Levels[0].Count ? data.Levels[0][i] : null;
                    var eid = i < data.EntityIds.Count ? data.EntityIds[i] : null;
                    if (cache.ResolveRegion(cat, eid, allowDirectNameMatch: cache.IsClearCache) is { } matched)
                        regionToPoint.TryAdd(matched, i);
                }
            }
        }

        // Reserve space for the legend (right, left, top or bottom) and draw either the continuous color bar or categorical keys.
        double left = ExMargin, right = width - ExMargin, mapTop = outer.Y, mapBottom = outer.Bottom;
        if (ex?.Legend != null && (values.Count > 0 || categorical))
        {
            var legPos = (string?)ex.Legend.Attribute("pos") ?? "r";
            var legAlign = (string?)ex.Legend.Attribute("align") ?? "min";
            var legOverlay = (string?)ex.Legend.Attribute("overlay") is "1" or "true";

            if (categorical)
            {
                var keySize = ExKey * style.Size;
                var keyGap = ExKeyGap * style.Size;
                var entryGap = ExEntryGap * style.Size;
                var widths = categories.Select(c => keySize + keyGap + Width(c!, style)).ToList();
                if (legPos is "t" or "b")
                {
                    var rowW = widths.Sum() + entryGap * Math.Max(0, categories.Count - 1);
                    var startX = legAlign switch { "min" => ExMargin, "max" => width - ExMargin - rowW, _ => (width - rowW) / 2 };
                    var rowY = legPos == "t" ? outer.Y - ExTitleGap + ExLegendGap : outer.Bottom - lineHeight - CreditSize - 8;
                    var cxPos = startX;
                    for (var i = 0; i < categories.Count; i++)
                    {
                        var fill = new SolidFill(AutoColor(i));
                        svg.Append(Rect(new Box(cxPos, rowY + 0.66 * style.Size - keySize / 2, keySize, keySize), fill, null, snap: false));
                        svg.Append(text.Label(categories[i]!, style, cxPos + keySize + keyGap, rowY + Ascent(style)));
                        cxPos += widths[i] + entryGap;
                    }
                    if (!legOverlay)
                    {
                        if (legPos == "t") mapTop = rowY + lineHeight + ExLegendPlotGap;
                        else mapBottom = rowY - ExLegendPlotGap;
                    }
                }
                else
                {
                    var colW = widths.Count > 0 ? widths.Max() : 0;
                    var colH = categories.Count * (lineHeight + 3);
                    var x = legPos == "l" ? ExMargin + MapLegendInset : width - ExMargin - MapLegendInset - colW;
                    var startY = legAlign switch
                    {
                        "max" => Math.Max(outer.Y, outer.Bottom - colH - 16),
                        "ctr" => outer.Y + Math.Max(0, (outer.H - colH) / 2),
                        _ => outer.Y - ExTitleGap + ExLegendGap,
                    };
                    for (var i = 0; i < categories.Count; i++)
                    {
                        var ry = startY + i * (lineHeight + 3);
                        var fill = new SolidFill(AutoColor(i));
                        svg.Append(Rect(new Box(x, ry + 0.66 * style.Size - keySize / 2, keySize, keySize), fill, null, snap: false));
                        svg.Append(text.Label(categories[i]!, style, x + keySize + keyGap, ry + Ascent(style)));
                    }
                    if (!legOverlay)
                    {
                        if (legPos == "l") left = x + colW + MapLegendGap;
                        else right = x - MapLegendGap;
                    }
                }
            }
            else if (scale != null)
            {
                var (low, high) = (NumberFormat.Format(scale.MinVal, format, culture), NumberFormat.Format(scale.MaxVal, format, culture));
                var midText = scale.IsDiverging && scale.MidVal is { } mv ? NumberFormat.Format(mv, format, culture) : null;
                var name = series.Name ?? "";
                var id = paint.NewId("scale");

                if (legPos is "t" or "b")
                {
                    // Horizontal color scale bar (low on left, high on right).
                    const double hBarW = 110, hBarH = ScaleBarWidth;
                    var lowW = Width(low, style);
                    var highW = Width(high, style);
                    var nameW = name.Length > 0 ? Width(name, style) + 8 : 0;
                    var totalW = nameW + lowW + ScaleLabelGap + hBarW + ScaleLabelGap + highW;
                    var x = legAlign switch { "min" => ExMargin, "max" => width - ExMargin - totalW, _ => (width - totalW) / 2 };
                    var rowY = legPos == "t" ? outer.Y - ExTitleGap + ExLegendGap : outer.Bottom - lineHeight - CreditSize - 10;
                    var midY = rowY + lineHeight / 2;
                    if (name.Length > 0)
                        svg.Append(text.Label(name, style, x, ExCenteredBaseline(style, midY)));
                    var lx = x + nameW;
                    svg.Append(text.Label(low, style, lx, ExCenteredBaseline(style, midY)));
                    var bx = lx + lowW + ScaleLabelGap;
                    AppendScaleGradient(id, scale, vertical: false);
                    svg.Append($"<rect x=\"{Px(bx)}\" y=\"{Px(midY - hBarH / 2)}\" width=\"{Px(hBarW)}\" height=\"{Px(hBarH)}\" fill=\"url(#{id})\"/>");
                    svg.Append(text.Label(high, style, bx + hBarW + ScaleLabelGap, ExCenteredBaseline(style, midY)));
                    if (!legOverlay)
                    {
                        if (legPos == "t") mapTop = rowY + lineHeight + ExLegendPlotGap;
                        else mapBottom = rowY - ExLegendPlotGap;
                    }
                }
                else
                {
                    // Vertical color scale bar (high at top, low at bottom) on right or left.
                    var maxLblW = Math.Max(Width(low, style), Math.Max(Width(high, style), midText != null ? Width(midText, style) : 0));
                    var legendWidth = Math.Max(Width(name, style), ScaleBarWidth + ScaleLabelGap + maxLblW);
                    var x = legPos == "l" ? ExMargin + MapLegendInset : width - ExMargin - MapLegendInset - legendWidth;
                    var totalH = lineHeight + style.Size + ScaleBarHeight;
                    var lineTop = legAlign switch
                    {
                        "max" => Math.Max(outer.Y, outer.Bottom - totalH - 18),
                        "ctr" => outer.Y + Math.Max(0, (outer.H - totalH) / 2),
                        _ => outer.Y - ExTitleGap + ExLegendGap,
                    };
                    if (name.Length > 0)
                        svg.Append(text.Label(name, style, x, lineTop + Ascent(style)));
                    var barTop = lineTop + (name.Length > 0 ? lineHeight + style.Size : 0);
                    // Measured across chartex-map..map4: bar sits 0.75 pt inside the legend column.
                    var barX = x + 0.75;
                    AppendScaleGradient(id, scale, vertical: true);
                    svg.Append($"<rect x=\"{Px(barX)}\" y=\"{Px(barTop)}\" width=\"{Px(ScaleBarWidth)}\" height=\"{Px(ScaleBarHeight)}\" fill=\"url(#{id})\"/>");
                    var labelX = barX + ScaleBarWidth + ScaleLabelGap;
                    svg.Append(text.Label(high, style, labelX, ExCenteredBaseline(style, barTop)));
                    if (midText != null)
                        svg.Append(text.Label(midText, style, labelX, ExCenteredBaseline(style, barTop + ScaleBarHeight / 2)));
                    svg.Append(text.Label(low, style, labelX, ExCenteredBaseline(style, barTop + ScaleBarHeight)));
                    if (!legOverlay)
                    {
                        if (legPos == "l") left = x + legendWidth + MapLegendGap;
                        else right = x - MapLegendGap;
                    }
                }
            }
        }

        var mapWidth = Math.Max(1, right - left);
        var mapHeight = Math.Max(1, mapBottom - mapTop);
        var box = new Box(left + MapLeftShare * mapWidth, mapTop, Math.Max(1, mapWidth * (1 - MapLeftShare)), mapHeight);
        if (cache is { Regions.Count: > 0 })
            svg.Append(Regions(series, data, cache, geography, box, regionToPoint, scale, categorical, categories));

        // Credits at the bottom right: the map's provider, the sources below it where they fit.
        var credit = style with { Size = CreditSize };
        var baseline = height - ExMargin - Descent(credit);
        var sources = cache is { Copyrights.Count: > 0 } ? "© " + string.Join(", ", cache.Copyrights) : "";
        if (sources.Length > 0 && Width(sources, credit) <= right - ExMargin)
        {
            svg.Append(text.Label(sources, credit, right - Width(sources, credit), baseline));
            baseline -= LineHeight(credit);
        }
        if ((string?)geography?.Attribute("attribution") is { Length: > 0 } attribution)
            svg.Append(text.Label(attribution, credit, right - Width(attribution, credit), baseline));
        return svg.ToString();
    }

    void AppendScaleGradient(string id, ValueColorScale scale, bool vertical)
    {
        // The scale runs between its colors in linear light (measured: its middle is lighter than an sRGB mix).
        defs.Append(vertical
            ? $"<linearGradient id=\"{id}\" x1=\"0\" y1=\"0\" x2=\"0\" y2=\"1\">"
            : $"<linearGradient id=\"{id}\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"0\">");
        const int steps = 8;
        for (var i = 0; i <= steps; i++)
        {
            var t = i / (double)steps;
            var ratio = vertical ? 1.0 - t : t;
            var value = scale.MinVal + (scale.MaxVal - scale.MinVal) * ratio;
            var color = scale.Map(value);
            defs.Append($"<stop offset=\"{Units.Css4(t)}\" stop-color=\"{color.ToHex()}\"/>");
        }
        defs.Append("</linearGradient>");
    }

    /// <summary>A length in tenths of a pixel as SVG number ("-12.3", ".5").</summary>
    static string Tenths(long tenths)
    {
        var text = (Math.Abs(tenths) / 10).ToString(CultureInfo.InvariantCulture);
        var digit = Math.Abs(tenths) % 10;
        var number = digit == 0 ? text : text == "0" ? "." + digit : text + "." + digit;
        return tenths < 0 ? "-" + number : number;
    }

    /// <summary>
    /// The colors of a region map's scale, measured with the default theme: the lightest accent 1 at 20 % luminance
    /// plus 80 % at the bottom, accent 1 with 86.8 % of its lightness and 77.2 % of its saturation at the top.
    /// </summary>
    (RgbColor Top, RgbColor Bottom) ScaleColors()
    {
        var accent = colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "accent1")));
        var (h, s, l) = accent.ToHsl();
        var bottom = colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "accent1"),
            new XElement(Ns.A + "lumMod", new XAttribute("val", "20000")), new XElement(Ns.A + "lumOff", new XAttribute("val", "80000"))));
        return (RgbColor.FromHsl(h, s * 0.772, l * 0.868), bottom);
    }

    /// <summary>
    /// The cached regions fitted into the box and centered: supports Robinson, Mercator, Miller and Albers Equal-Area
    /// Conic projections (automatic: world in Robinson, smaller areas in Mercator); outlines simplified to points at
    /// least 0.35 pt apart and shapes under 0.3 pt left out; colors matched regions by value scale or category and
    /// draws region labels where requested by regionLabelLayout / dataLabels.
    /// </summary>
    string Regions(
        ExSeries series,
        ExData data,
        GeoCache cache,
        XElement? geography,
        Box box,
        Dictionary<GeoCache.Region, int> regionToPoint,
        ValueColorScale? colorScale,
        bool categorical,
        List<string?> categories)
    {
        var viewedType = (string?)geography?.Attribute("viewedRegionType");
        var drawnRegions = viewedType == "dataOnly" && regionToPoint.Count > 0
            ? cache.Regions.Where(regionToPoint.ContainsKey).ToList()
            : cache.Regions;
        var all = drawnRegions.SelectMany(r => r.Rings).SelectMany(p => p).ToList();
        if (all.Count == 0)
            return "";
        var minLat = all.Min(p => p.Lat);
        var maxLat = all.Max(p => p.Lat);
        var minLon = all.Min(p => p.Lon);
        var maxLon = all.Max(p => p.Lon);
        var projection = (string?)geography?.Attribute("projectionType") switch
        {
            "mercator" => (Func<double, double, (double X, double Y)>)Mercator,
            "miller" => Miller,
            "robinson" => Robinson,
            "albers" => CreateAlbers(minLat, maxLat, minLon, maxLon),
            _ => maxLon - minLon > 180 ? Robinson : Mercator,
        };
        var projected = drawnRegions.Select(r => (Region: r, Rings: r.Rings.Select(ring => ring.Select(p => projection(p.Lat, p.Lon)).ToList()).ToList())).ToList();
        double x0 = double.MaxValue, x1 = double.MinValue, y0 = double.MaxValue, y1 = double.MinValue;
        foreach (var point in projected.SelectMany(r => r.Rings).SelectMany(p => p))
        {
            (x0, x1) = (Math.Min(x0, point.X), Math.Max(x1, point.X));
            (y0, y1) = (Math.Min(y0, point.Y), Math.Max(y1, point.Y));
        }
        var scale = Math.Min(box.W / Math.Max(1e-9, x1 - x0), box.H / Math.Max(1e-9, y1 - y0));
        var ox = box.X + box.W / 2 - (x0 + x1) / 2 * scale;
        var oy = box.Y + box.H / 2 + (y0 + y1) / 2 * scale;
        var defaultFill = new SolidFill(colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1"), new XElement(Ns.A + "lumMod", new XAttribute("val", "88000")))));
        var defaultBorder = ExExplicitOutline(series.Element.Element(Cx + "spPr"))
            ?? (chartStyle?.Element(Ns.Cs + "dataPoint")?.Element(Ns.Cs + "spPr")?.Element(Ns.A + "ln") is { } styleLine
                ? OutlineReader.Merge([(ResolvePlaceholder(styleLine), colors)])
                : new Outline(3175, new SolidFill(RgbColor.White), "solid", "flat", "round", 8, "sng"));
        var fillAttributes = paint.Fill(defaultFill, 0, 0, defs);
        var strokeAttributes = paint.Stroke(defaultBorder, 0, 0, defs);
        var svg = new StringBuilder($"<g{fillAttributes}{strokeAttributes} fill-rule=\"evenodd\">");

        var labelLayout = (string?)series.LayoutProperties?.Element(Cx + "regionLabelLayout")?.Attribute("val") ?? "none";
        var labelsElement = series.Element.Element(Cx + "dataLabels");
        var drawLabels = labelLayout != "none" || labelsElement != null;
        var labelCandidates = new List<(GeoCache.Region Region, int PointIdx, Fill Fill, double Cx, double Cy, double W, double H)>();

        foreach (var (region, rings) in projected)
        {
            var path = new StringBuilder();
            double bestArea = 0, bestCx = 0, bestCy = 0, bestW = 0, bestH = 0;
            foreach (var ring in rings)
            {
                var points = ring.Select(p => (X: ox + p.X * scale, Y: oy - p.Y * scale)).ToList();
                var rMinX = points.Min(p => p.X);
                var rMaxX = points.Max(p => p.X);
                var rMinY = points.Min(p => p.Y);
                var rMaxY = points.Max(p => p.Y);
                var rw = rMaxX - rMinX;
                var rh = rMaxY - rMinY;
                if (rw < 0.3 && rh < 0.3)
                    continue;
                if (drawLabels && rw * rh > bestArea)
                {
                    bestArea = rw * rh;
                    bestCx = points.Average(p => p.X);
                    bestCy = points.Average(p => p.Y);
                    bestW = rw;
                    bestH = rh;
                }
                var kept = new List<(double X, double Y)> { points[0] };
                for (var i = 1; i < points.Count; i++)
                {
                    var last = kept[^1];
                    if (i == points.Count - 1 || Math.Abs(points[i].X - last.X) + Math.Abs(points[i].Y - last.Y) >= 0.35)
                        kept.Add(points[i]);
                }
                if (kept.Count < 3)
                    continue;
                // Steps between positions rounded to tenths of a pixel keep the outlines short.
                var tenths = kept.Select(p => ((long)Math.Round(p.X * PxPerPt * 10), (long)Math.Round(p.Y * PxPerPt * 10))).ToList();
                path.Append('M').Append(Tenths(tenths[0].Item1)).Append(' ').Append(Tenths(tenths[0].Item2)).Append('l');
                for (var i = 1; i < tenths.Count; i++)
                {
                    var (dx, dy) = (tenths[i].Item1 - tenths[i - 1].Item1, tenths[i].Item2 - tenths[i - 1].Item2);
                    if (dx == 0 && dy == 0)
                        continue;
                    path.Append(Tenths(dx));
                    if (dy >= 0)
                        path.Append(' ');
                    path.Append(Tenths(dy));
                    path.Append(' ');
                }
                path.Append('z');
            }
            if (path.Length == 0)
                continue;

            Fill regionFill = defaultFill;
            Outline? regionBorder = null;
            var hasPoint = regionToPoint.TryGetValue(region, out var ptIdx);
            if (hasPoint)
            {
                if (ExExplicitFill(series.DataPoint(ptIdx)?.Element(Cx + "spPr")) is { } ptFill)
                    regionFill = ptFill;
                else if (categorical && ptIdx < data.ColorCategories.Count && data.ColorCategories[ptIdx] is { Length: > 0 } cc)
                    regionFill = new SolidFill(AutoColor(categories.IndexOf(cc)));
                else if (colorScale != null && ptIdx < data.Values.Count && data.Values[ptIdx] is { } v)
                    regionFill = new SolidFill(colorScale.Map(v));
                regionBorder = ExExplicitOutline(series.DataPoint(ptIdx)?.Element(Cx + "spPr"));
            }

            if (ReferenceEquals(regionFill, defaultFill) && regionBorder == null)
                svg.Append($"<path d=\"{path}\"/>");
            else
                svg.Append($"<path d=\"{path}\"{paint.Fill(regionFill, 0, 0, defs)}{(regionBorder != null ? paint.Stroke(regionBorder, 0, 0, defs) : "")}/>");

            if (drawLabels && bestArea > 0 && (hasPoint || labelLayout == "showAll"))
                labelCandidates.Add((region, hasPoint ? ptIdx : -1, regionFill, bestCx, bestCy, bestW, bestH));
        }
        svg.Append("</g>");

        // Draw map region labels (bestFitOnly skips labels that exceed the region's bounds or collide with prior labels).
        if (labelCandidates.Count > 0)
        {
            var baseStyle = Style(labelsElement?.Element(Cx + "txPr") is { } lt ? new XElement(Ns.C + "txPr", lt.Elements()) : null, "dataLabel");
            if (baseStyle.Size > 8)
                baseStyle = baseStyle with { Size = 8 };
            var placed = new List<Box>();
            foreach (var cand in labelCandidates.OrderByDescending(c => c.W * c.H))
            {
                string? labelText;
                TextStyle lblStyle = baseStyle;
                XElement? lblSpPr = null;
                if (cand.PointIdx >= 0 && labelsElement != null)
                {
                    var raw = cand.PointIdx < data.Values.Count ? data.Values[cand.PointIdx] : null;
                    var cat = data.Levels.Count > 0 && cand.PointIdx < data.Levels[0].Count ? data.Levels[0][cand.PointIdx] : cand.Region.Name;
                    var dl = ResolveExDataLabel(labelsElement, cand.PointIdx, series.Name, cat, raw, data.Format, "ctr",
                        defaultShowValue: raw != null && labelLayout == "none", defaultShowCategory: labelLayout != "none");
                    if (dl == null)
                        continue;
                    labelText = dl.Text;
                    lblStyle = dl.Style.Size > 8 ? dl.Style with { Size = 8 } : dl.Style;
                    lblSpPr = dl.SpPr;
                }
                else
                {
                    labelText = cand.PointIdx >= 0 && data.Levels.Count > 0 && cand.PointIdx < data.Levels[0].Count
                        ? data.Levels[0][cand.PointIdx] : cand.Region.Name;
                }
                if (string.IsNullOrWhiteSpace(labelText))
                    continue;
                var lw = Width(labelText, lblStyle);
                var lh = LineHeight(lblStyle);
                var lines = new List<string> { labelText };
                if (labelLayout != "showAll" && lw > cand.W * 0.85 && labelText.Contains(' '))
                {
                    var wrapped = WrapCharacters(labelText, lblStyle, cand.W * 0.85);
                    if (wrapped.Count > 0 && wrapped.Count <= 2)
                    {
                        lines = wrapped;
                        lw = lines.Max(l => Width(l, lblStyle));
                    }
                }
                var totalH = lines.Count * lh;
                var rect = new Box(cand.Cx - lw / 2, cand.Cy - totalH / 2, lw, totalH);
                if (labelLayout != "showAll")
                {
                    if (lw > cand.W * 0.88 || totalH > cand.H * 0.88)
                        continue;
                    if (placed.Any(b => b.X < rect.Right + 2 && b.Right + 2 > rect.X && b.Y < rect.Bottom + 1 && b.Bottom + 1 > rect.Y))
                        continue;
                }
                placed.Add(rect);
                var finalStyle = labelsElement?.Element(Cx + "txPr") != null ? lblStyle : Contrasting(lblStyle, cand.Fill);
                if (lines.Count == 1)
                    svg.Append(DrawExDataLabel(lines[0], finalStyle, lblSpPr, rect.X, rect.Y, ExCenteredBaseline(finalStyle, cand.Cy)));
                else
                {
                    var y = rect.Y;
                    foreach (var line in lines)
                    {
                        var lineW = Width(line, finalStyle);
                        svg.Append(DrawExDataLabel(line, finalStyle, lblSpPr, cand.Cx - lineW / 2, y));
                        y += lh;
                    }
                }
            }
        }
        return svg.ToString();
    }
}
