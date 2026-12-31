using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

// The style and the colors of a chart: its numbers in Excel's galleries, what is put on in the looks of the chart's style, and turning it into another.

public sealed partial class Chart
{
    /// <summary>
    /// The number of the chart's style in Excel's gallery: 201 and on for those of today, 1 to 48 for the ones of 2007. Another number gives all pieces its looks but for what was changed by hand, and does what
    /// the style does beside that: it may put a title or labels on, move the legend, hide an axis, set the room between columns. <see cref="StylesFor"/> names those made for a kind of chart; any other goes too.
    /// What is added to the chart later looks as its style says.
    /// </summary>
    public int Style { get => StyleNumber; set => Restyle(value); }

    /// <summary>
    /// The number of the scheme of colors the series, or the points of a pie, take in turn: 10 for the theme's accents, 11 to 13 for three of them, 14 to 19 for one accent from dark to light and 21 to 26 from
    /// light to dark, 20 for greys, 1 to 9 for the colors of the styles of 2007. Colors given by hand stay.
    /// </summary>
    public int ColorScheme { get => LookPart.Of(Sheet.Workbook, Part).Colors ?? LookColors.After(StyleNumber); set => Recolor(value); }

    /// <summary>The number of the scheme as macros are told it: a chart without a part for its colors has those of its style of 2007.</summary>
    internal int ColorNumber => LookPart.Of(Sheet.Workbook, Part).Colors ?? (StyleNumber is >= 1 and <= 48 and var number ? (number - 1) % 8 + 1 : LookColors.Usual);

    /// <summary>The numbers of the styles Excel's gallery is made of for a kind of chart, the one new charts have first.</summary>
    public static IReadOnlyList<int> StylesFor(ChartKind kind) => LookTable.For(kind);

    /// <summary>Whether the chart gets the looks of a style at present: they are set for all of it at the end.</summary>
    bool styling;

    /// <summary>Whether the change that is made at present added pieces that are to get the looks of the chart's style.</summary>
    bool added;

    /// <summary>Whether the parts beside the chart name a style that is known: what is added to the chart looks as it says.</summary>
    bool HasLooks => !Extended && !IsPlain && LookPart.Of(Sheet.Workbook, Part).Style is { } style && LookTable.Has(style);

    /// <summary>The style and the colors the parts beside the chart name, where they are ones that are known; null for a chart without.</summary>
    LookSource? Source(int? style = null, int? scheme = null)
    {
        var (had, colors) = LookPart.Of(Sheet.Workbook, Part);
        return (style ?? had) is { } number && (number == 0 || LookTable.Has(number)) ? new LookSource(Sheet.Workbook.DrawingColors.Theme, number, scheme ?? colors ?? LookColors.Usual, new LookPlaces(Root)) { Host = Sheet.Workbook.Host } : null;
    }

    /// <summary>The looks to give to what a change adds to the chart, and to series whose colors depend on how many there are; null for a chart without a style.</summary>
    LookSource? Following() => !styling && HasLooks ? Source() : null;

    /// <summary>Gives what a change added the looks of the chart's style.</summary>
    void Follow(LookSource was)
    {
        var now = Source(was.Style, was.Scheme)!;
        CountPoints(was, now);
        var moved = LookColors.Spreads(now.Scheme) && !now.Places.Same(was.Places);
        // New pieces look as the usual style of the kind has them to begin with.
        var usual = now.Scheme == LookColors.Usual && now.Style == LookTable.Usual(Kind);
        if (moved || added && !usual)
            Dress(moved ? was : null, now, piece => moved && LookSource.IsPlaced(piece));
        else if (added)
        {
            foreach (var element in Root.DescendantsAndSelf())
                element.RemoveAnnotations<FreshLooks>();
        }
        added = false;
    }

    /// <summary>
    /// Has series whose points have a color each say the looks of as many points as there are. Those of a point that is gone go with it where nothing was said of them by hand; what was, stays for the case that the
    /// point comes back, as Excel remembers it.
    /// </summary>
    void CountPoints(LookSource was, LookSource now)
    {
        foreach (var series in Root.Descendants().Where(e => e.Name == C + "ser" && LookPlaces.GroupOf(e) != null && e.Elements(C + "dPt").Elements(C + "spPr").Any() && LookPlaces.Varies(e)).ToList())
        {
            var (piece, count) = (LookSource.PieceOf(series), LookPlaces.PointsOf(series));
            if (piece is not ("dataPoint" or "dataPoint3D") || count == 0)
                continue;
            bool IsGone(XElement point) => LookPlaces.IndexOf(point) >= count;
            foreach (var gone in series.Elements(C + "dPt").Where(IsGone).ToList())
            {
                if (gone.Elements().All(e => e.Name.LocalName is "idx" or "invertIfNegative" or "bubble3D" or "extLst" || e.Name.LocalName == "spPr" && Dressing.Same(e, was.Shape(piece, gone))))
                    gone.Remove();
            }
            if (series.Element(C + "dLbls") is { } labels)
            {
                foreach (var gone in labels.Elements(C + "dLbl").Where(IsGone).ToList())
                {
                    if (IsLike(gone, labels) && Dressing.BodiesOf(gone).SelectMany(b => b.Descendants(A + "defRPr")).All(d => was.Letters("dataLabel", gone) is { } letters && Dressing.Same(d, letters.Letters)))
                        gone.Remove();
                }
            }
            foreach (var made in AddPoints(series, count))
                Dress(made, piece, null, now, new FreshLooks(), false);
            Point(series, now.Style, now);
        }
    }

    /// <summary>Gives pieces of the chart the looks of a style.</summary>
    /// <param name="was">The looks they had from the style before; null where that is not known: what is said of them stays then.</param>
    /// <param name="now">The looks to give.</param>
    /// <param name="which">The pieces beside those just made.</param>
    /// <param name="anew">Whether what was changed by hand goes too.</param>
    void Dress(LookSource? was, LookSource now, Func<string, bool> which, bool anew = false)
    {
        foreach (var element in Root.DescendantsAndSelf().ToList())
        {
            var fresh = element.Annotation<FreshLooks>();
            element.RemoveAnnotations<FreshLooks>();
            if (LookSource.PieceOf(element) is { } piece && (fresh != null || which(piece)) && !IsBare(element, piece))
                Dress(element, piece, was, now, fresh, anew);
        }
    }

    static void Dress(XElement element, string piece, LookSource? was, LookSource now, FreshLooks? fresh, bool anew)
    {
        if (piece == "dataPointMarker" && !Sign(element, was, now, fresh, anew))
            return;
        if (anew)
        {
            foreach (var body in Dressing.BodiesOf(element))
            {
                body.Descendants(A + "defRPr").ToList().ForEach(d => d.RemoveAll());
                body.Descendants(A + "rPr").ToList().ForEach(r => r.ReplaceWith(new XElement(r.Name, r.Attribute("lang"))));
            }
        }
        if (IsShaped(element, fresh, anew) && now.Shape(piece, element) is { } shape)
        {
            var said = element.Element(C + "spPr");
            var had = fresh != null ? fresh.Shape : was?.Shape(piece, element);
            // Points without a line between them keep that, and how wide the line nobody sees would be.
            if (piece == "dataPointLine" && said?.Element(A + "ln") is { } hidden && hidden.Element(A + "noFill") != null && LookPlaces.GroupOf(element)?.Name.LocalName is { } kind && kind is "scatterChart" or "stockChart")
            {
                shape = Unlined(shape, (string?)hidden.Attribute("w"));
                if (had != null)
                {
                    had = new XElement(had);
                    had.Elements(A + "ln").Remove();
                    had.Add(new XElement(hidden));
                }
                else
                    said.Elements(A + "ln").Remove();
            }
            if (anew)
                said?.Remove();
            Dressing.Shape(element, had, shape, LookSource.IsSolid(piece));
        }
        // Single labels and entries of a legend say of their letters what is their own, if anything.
        if (element.Name.LocalName is "dLbl" or "legendEntry" && !Dressing.BodiesOf(element).Any(b => b.Descendants(A + "defRPr").Any()) || now.Letters(piece, element) is not { } letters)
            return;
        (XElement, bool, bool)? old = fresh?.Letters is { } made ? (made, false, false) : fresh == null ? was?.Letters(piece, element) : null;
        Dressing.Letters(element, old, letters, piece == "axisTitle" ? Rotation(element) : piece is "categoryAxis" or "valueAxis" or "seriesAxis" ? "-60000000" : "0");
    }

    /// <summary>Whether an element has no looks to be given: an axis that is hidden, labels that are taken away, a series whose points have looks each.</summary>
    static bool IsBare(XElement element, string piece) => piece switch
    {
        "categoryAxis" or "valueAxis" or "seriesAxis" or "dataLabel" => Flag(element, "delete", false),
        _ => element.Name.LocalName == "ser" && LookPlaces.Varies(element) && element.Element(C + "spPr") == null,
    };

    /// <summary>
    /// Whether a piece gets the shape its style says: labels have the box they were put on with, whatever style comes later, single ones and points say of theirs what they did, and entries of a legend have none.
    /// </summary>
    static bool IsShaped(XElement element, FreshLooks? fresh, bool anew) => element.Name.LocalName switch
    {
        "dLbls" => anew || fresh != null || element.Element(C + "spPr") == null,
        "dLbl" => fresh?.Shape != null || anew && element.Element(C + "spPr") != null,
        "dPt" => element.Element(C + "spPr") != null || LookPlaces.Varies(element.Ancestors().First(e => e.Name.LocalName == "ser")),
        "legendEntry" => false,
        _ => true,
    };

    /// <summary>A look of a line without the line.</summary>
    static XElement Unlined(XElement shape, string? width)
    {
        var made = new XElement(shape);
        if (made.Element(A + "ln") is { } line)
        {
            line.SetAttributeValue("w", width);
            line.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill")?.ReplaceWith(new XElement(A + "noFill"));
        }
        return made;
    }

    /// <summary>Gives the points of a line the sign of a style; false for ones without a sign.</summary>
    static bool Sign(XElement marker, LookSource? was, LookSource now, FreshLooks? fresh, bool anew)
    {
        if (Val(marker, "symbol") == "none")
            return false;
        if (now.Style == 0)
            return true;
        var next = now.Marker(marker);
        if (next.Symbol == "none")
        {
            // A style without signs takes away those another one gave.
            if (!anew && Val(marker, "symbol") is { } mine && mine != (fresh != null ? fresh.Symbol : was?.Marker(marker).Symbol))
                return true;
            marker.ReplaceNodes(new XElement(C + "symbol", new XAttribute("val", "none")));
            return false;
        }
        var old = fresh != null ? (fresh.Symbol, fresh.Size) : was?.Marker(marker);
        foreach (var (name, had, wanted) in new[] { ("symbol", old?.Symbol, next.Symbol), ("size", old?.Size, next.Size) })
        {
            if (had != FreshLooks.Own && (Val(marker, name) is not { } own || anew || own == had))
                Set(marker, name, wanted, ChartXml.Marker);
        }
        return true;
    }

    /// <summary>How a title of an axis stands that says nothing of it: upright beside an axis at the side.</summary>
    static string Rotation(XElement title) => title.Ancestors().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)) is { } axis && Val(axis, "axPos") is "l" or "r" ? "-5400000" : "0";

    /// <summary>Gives a piece that says nothing of its looks those of the chart's style, as an axis has them that shows again.</summary>
    internal void Clothe(XElement element)
    {
        if (element.Element(C + "spPr") == null && element.Element(C + "txPr") == null && LookSource.PieceOf(element) is { } piece && Source() is { } look)
            Dress(element, piece, null, look, null, false);
    }

    /// <summary>Gives a series, with its points, or one point the looks of the chart's style again; false for a chart without a style that is known.</summary>
    internal bool Restore(XElement element)
    {
        if (!HasLooks)
            return false;
        Styled(() =>
        {
            var (look, series) = (Source()!, element.AncestorsAndSelf(C + "ser").First());
            if (!LookPlaces.Varies(series))
            {
                foreach (var point in element.DescendantsAndSelf(C + "dPt").ToList())
                    point.Elements().Where(e => e.Name.LocalName is "spPr" or "marker").Remove();
            }
            foreach (var one in element.DescendantsAndSelf().Where(e => e.Name.LocalName is "ser" or "dPt" or "marker").ToList())
            {
                if (LookSource.PieceOf(one) is { } piece && !IsBare(one, piece))
                    Dress(one, piece, null, look, null, true);
            }
        });
        return true;
    }

    /// <summary>The look the chart's style gives a series at the place it has; null for a chart without a style that is known.</summary>
    internal XElement? LookOf(XElement series) => Following() is { } look && LookSource.PieceOf(series) is { } piece ? look.Shape(piece, series) : null;

    /// <summary>Has a piece whose looks are those of new charts get the ones of the chart's style when the change is done.</summary>
    /// <param name="element">The piece.</param>
    /// <param name="chosen">Whether the sign of a line is one that was asked for.</param>
    internal void Freshen(XElement element, bool chosen = false)
    {
        if (IsPlain || !styling && !HasLooks)
            return;
        FreshLooks.Mark(element, false);
        added = true;
        if (chosen && element.Annotation<FreshLooks>() is { } fresh)
            (fresh.Symbol, fresh.Size) = (FreshLooks.Own, FreshLooks.Own);
    }

    // --- Another style --------------------------------------------------------------------------------------------------

    void Restyle(int number)
    {
        var (book, first) = (Sheet.Workbook, number is >= 1 and <= 48);
        if (!first && !LookTable.Has(number) || first && Extended)
            throw new ArgumentOutOfRangeException(nameof(number), number, $"There is no style of this number for a chart of the kind {Kind}.");
        // The schemes of 2007 go on in those of today that are most like them.
        var scheme = LookColors.Today(ColorScheme);
        if (Extended)
        {
            Change(() => SwitchNewer(number));
            LookPart.Give(book, Part, number, scheme);
            return;
        }
        Styled(() =>
        {
            if (first)
            {
                Undress();
                Numbered(number);
                return;
            }
            var was = Source();
            Switch(number);
            Complete();
            foreach (var series in Root.Descendants(C + "ser").Where(e => LookPlaces.GroupOf(e) != null && LookPlaces.Varies(e)).ToList())
                Point(series, number, was);
            Dress(was, Source(number, scheme)!, _ => true);
            Simplify(number);
            Numbered(LookColors.Before(scheme));
        });
        LookPart.Give(book, Part, first ? null : number, first ? null : scheme);
    }

    /// <summary>Changes the chart without giving what is added the looks of the style it has.</summary>
    void Styled(Action change)
    {
        styling = true;
        try
        {
            Change(change);
        }
        finally
        {
            styling = false;
        }
    }

    void Recolor(int scheme)
    {
        if (!LookColors.Has(scheme))
            throw new ArgumentOutOfRangeException(nameof(scheme), scheme, "There are schemes of colors from 1 to 26.");
        var (book, had) = (Sheet.Workbook, LookPart.Of(Sheet.Workbook, Part));
        if (had.Colors == scheme)
            return;
        if (Extended)
        {
            LookPart.Give(book, Part, had.Style is { } style && LookTable.Has(style) ? style : LookTable.Usual(Kind), scheme);
            Change(() => { });
            return;
        }
        Styled(() =>
        {
            // A chart without a style has colors alone: those of its places, said of each.
            var number = had.Style is { } known && LookTable.Has(known) ? known : 0;
            var was = number > 0 || had.Colors != null ? Source(number, had.Colors ?? LookColors.Usual) : null;
            if (number == 0)
                Complete();
            Dress(was, Source(number, scheme)!, piece => number > 0 || LookSource.IsPlaced(piece));
            Numbered(LookColors.Before(scheme));
        });
        LookPart.Give(book, Part, had.Style, scheme);
    }

    /// <summary>Gives all pieces the looks of the chart's style again, those that were changed by hand with them.</summary>
    public void ResetLooks()
    {
        if (Extended)
        {
            Change(() => Root.Descendants().Where(e => e.Name.Namespace == ExtendedXml.Cx && e.Name.LocalName is "spPr" or "txPr").Remove());
            return;
        }
        Styled(() =>
        {
            if (Source() is not { } look)
            {
                Undress();
                return;
            }
            foreach (var point in Root.Descendants(C + "dPt").Where(p => !LookPlaces.Varies(p.Ancestors().First(e => e.Name.LocalName == "ser"))).ToList())
                point.Elements(C + "spPr").Remove();
            Complete();
            Dress(null, look, _ => true, true);
        });
    }

    /// <summary>Gives the series and points the colors of their places again; the rest of their looks stays.</summary>
    public void ResetColors()
    {
        if (Extended)
        {
            Change(() => Region!.Descendants(ExtendedXml.Cx + "spPr").Where(p => p.Parent!.Name.LocalName is "series" or "dataPt").Remove());
            return;
        }
        Styled(() =>
        {
            var look = Source() ?? Source(0, ColorScheme)!;
            foreach (var element in Root.Descendants().Where(e => e.Name.LocalName is "ser" or "dPt" or "marker" or "bandFmt" or "trendline").ToList())
            {
                if (LookSource.PieceOf(element) is not { } piece || element.Element(C + "spPr") is not { } said || look.Shape(piece, element) is not { } usual)
                    continue;
                foreach (var (own, now) in new[] { (said, usual), (said.Element(A + "ln"), usual.Element(A + "ln")) })
                {
                    if (own?.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill" or "blipFill") is { } painted
                        && now?.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill") is { } color)
                        painted.ReplaceWith(new XElement(color));
                }
            }
        });
    }

    /// <summary>Says what a chart leaves open that has looks of its own in every style: the signs of lines, and the points that have a color each.</summary>
    void Complete()
    {
        foreach (var series in Root.Descendants().Where(e => e.Name.LocalName == "ser" && LookPlaces.GroupOf(e) != null).ToList())
        {
            var group = LookPlaces.GroupOf(series)!;
            var shown = group.Name.LocalName switch { "lineChart" => Flag(group, "marker", false), "scatterChart" => true, "radarChart" => Val(group, "radarStyle") == "marker", _ => false };
            if (shown && series.Element(C + "marker") == null)
                Put(series, new XElement(C + "marker"), ChartXml.Series);
            if (group.Name.LocalName is "surfaceChart" or "surface3DChart" && group.Element(C + "bandFmts") == null)
                Put(group, new XElement(C + "bandFmts", Enumerable.Range(0, LookPlaces.Bands).Select(i => new XElement(C + "bandFmt", new XElement(C + "idx", new XAttribute("val", i))))), Group);
            if (LookPlaces.Varies(series) && LookSource.PieceOf(series) is "dataPoint" or "dataPoint3D")
                AddPoints(series, LookPlaces.PointsOf(series));
        }
        SayLetters();
    }

    /// <summary>Has the chart itself say how its letters look, to begin with nothing.</summary>
    void SayLetters()
    {
        if (Root.Element(C + "txPr") == null)
            Put(Root, new XElement(C + "txPr", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XElement(A + "defRPr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))), Space);
    }

    /// <summary>Names the points of a series that are not named yet, without a look.</summary>
    static List<XElement> AddPoints(XElement series, int count)
    {
        var (had, all, kind) = (series.Elements(C + "dPt").Select(LookPlaces.IndexOf).ToHashSet(), new List<XElement>(), LookPlaces.GroupOf(series)?.Name.LocalName);
        for (var i = 0; i < Math.Min(count, 1000); i++)
        {
            if (had.Contains(i))
                continue;
            var made = new XElement(C + "dPt", new XElement(C + "idx", new XAttribute("val", i.ToString(CultureInfo.InvariantCulture))),
                kind is "barChart" or "bar3DChart" or "bubbleChart" ? new XElement(C + "invertIfNegative", new XAttribute("val", "0")) : null, new XElement(C + "bubble3D", new XAttribute("val", "0")));
            if (series.Elements(C + "dPt").LastOrDefault(p => LookPlaces.IndexOf(p) < i) is { } before)
                before.AddAfterSelf(made);
            else if (series.Elements(C + "dPt").FirstOrDefault() is { } after)
                after.AddBeforeSelf(made);
            else
                Put(series, made, ChartXml.Series);
            all.Add(made);
        }
        return all;
    }

    /// <summary>Takes all looks away: those of the styles of 2007 are the program's that shows the chart. Labels keep their boxes, and points say that no line joins them.</summary>
    void Undress()
    {
        var was = Source();
        foreach (var looks in Root.Descendants().Where(e => e.Name == C + "spPr" || e.Name == C + "txPr").ToList())
        {
            var (holder, line) = (looks.Parent!, looks.Element(A + "ln"));
            if (holder.Name.LocalName is "dLbls" or "dLbl" && looks.Name.LocalName == "spPr")
                continue;
            if (holder.Name.LocalName == "ser" && line?.Element(A + "noFill") != null && LookPlaces.GroupOf(holder)?.Name.LocalName is "scatterChart" or "stockChart")
                looks.ReplaceNodes(new XElement(A + "ln", line.Attribute("w"), new XElement(A + "noFill")));
            else
                looks.Remove();
        }
        foreach (var letters in Root.Descendants(A + "defRPr"))
            letters.RemoveAll();
        foreach (var piece in Root.Descendants().ToList())
        {
            if (piece.Name.LocalName is "bandFmts" || piece.Name.LocalName == "leaderLines" && !piece.HasElements || piece.Name.LocalName == "dPt" && !piece.Elements().Any(e => e.Name.LocalName is "explosion" or "marker" or "pictureOptions")
                || piece.Name.LocalName == "marker" && piece.Parent!.Name.LocalName == "ser" && Val(piece, "symbol") is { } sign && sign != "none" && sign == (was?.Marker(piece).Symbol ?? "circle"))
                piece.Remove();
        }
    }

    /// <summary>Has the chart say the number of a style of 2007, for programs that know the 48 of 2010 and for those that know only the first.</summary>
    void Numbered(int number)
    {
        Root.Elements().Where(e => e.Name.LocalName == "AlternateContent").Remove();
        Root.Elements(C + "style").Remove();
        Put(Root, ChartMarkup.StyleOf(number), Space);
    }

    static XElement? FillIn(XElement? properties) => properties?.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill");

    /// <summary>The fill, or the line's, a series has from its place: that of the chart's style, or the accent of its number where new charts look so.</summary>
    internal XElement FillOf(XElement series, int index)
    {
        if (Extended || Following() is not { } look || LookSource.PieceOf(series) is not { } piece)
            return ChartMarkup.Parse(ChartMarkup.Accent(index));
        var shape = look.Shape(piece, series);
        return new XElement(FillIn(piece is "dataPointLine" or "dataPointWireframe" ? shape?.Element(A + "ln") : shape) ?? new XElement(A + "solidFill", LookColors.At(look.Scheme, index, look.Places.Series)));
    }

    /// <summary>The color a series was given; null for that of its place.</summary>
    internal Styles.StyleColor? OwnColor(ChartSeries series)
    {
        if (series.Color is not { } color)
            return null;
        var usual = FillOf(series.Element, series.Index);
        return !series.Extended && (Dressing.Same(ShapeColors.Fill(color), usual) || Dressing.Same(FillIn(series.Drawn ? series.Element.Element(C + "spPr")?.Element(A + "ln") : series.Element.Element(C + "spPr")), usual)) ? null : color;
    }
}
