using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>Plot areas that are placed by hand, with the labels of their axes (layoutTarget outer) or without them (inner).</summary>
public sealed partial class ChartRenderer
{
    /// <summary>
    /// Fits the labels of the axes around a plot area that is placed by hand without them, and returns the area with them: labels end 1.5 pt inside
    /// its edges, names and numbers that reach beyond the ends of their axes 6 pt inside them. An upright axis of values is divided as in an automatic plot area,
    /// however high this one is, a level one by its own width. Names have the room between the plot area and the edge of the chart, but as much as they need
    /// where there is none at all (measured in Excel: 300 sizes at which the steps change, and 72 charts with names of all lengths near the edges of the
    /// chart: xlsx/print/c-placed).
    /// <para>
    /// A data table hangs from the plot area, one by itself from the labels below that, with columns as wide as the plot area and the names of its series
    /// and categories in a single line; it takes 12 pt more than its names at the left, by itself 6. Where the names of the series are wider than the room beside the plot area they
    /// are broken to fit there, and where that makes the table higher than the room below, it counts only so high, but one that hangs from the plot area with a line for every
    /// series at least (measured on 42 tables in Excel: xlsx/print/c-placed).
    /// </para>
    /// </summary>
    /// <param name="inner">The plot area.</param>
    /// <param name="room">The room of an automatic one with its labels.</param>
    /// <param name="table">The data table, if there is one.</param>
    /// <returns>The area with everything, and without the names in the table at its left, where the titles of axes stand.</returns>
    (Box Whole, Box Titled) Labelled(Box inner, Box room, List<AxisLayout> axes, DataTableLayout? table)
    {
        // Whether names are turned is known before the numbers beside them are divided.
        foreach (var names in axes.Where(a => itself && a.HasLabels && !a.Axis.IsValue && a.Dates == null && a.Levels.Count == 0))
            SetNear(names, names.Axis.Horizontal ? inner.W : inner.H, Free(inner, names.Side));
        ScaleValueAxes(axes, inner, (inner.W, room.H));
        double left = 0, top = 0, right = 0, bottom = 0;
        var column = 0.0;
        if (table != null)
        {
            NameRows(table, double.PositiveInfinity);
            if (table.NameWidth > inner.X)
                NameRows(table, Math.Max(0, inner.X));
            column = table.NameWidth;
        }
        void Reach(string side, double far)
        {
            switch (side)
            {
                case "l": left = Math.Max(left, far); break;
                case "r": right = Math.Max(right, far); break;
                case "b": bottom = Math.Max(bottom, far); break;
                case "t": top = Math.Max(top, far); break;
            }
        }
        var depths = new Dictionary<string, double>();
        if (table is { Apart: false })
        {
            FitDataTable(table, 0, room.H, inner.W);
            Reach("b", Math.Min(table.Height, Math.Max(Free(inner, "b"), table.HeaderHeight + table.Rows.Count * table.RowHeight.Series)));
            depths["b"] = table.Height - LabelColumnGap;
        }
        foreach (var layout in Outwards(axes))
        {
            var level = layout.Axis.Horizontal;
            var most = LabelRoom(inner, layout.Side, (depths.TryGetValue(layout.Side, out var before) ? before + LabelColumnGap : 0) + LabelGap(layout));
            if (near && layout.HasLabels && layout.Dates == null && layout.Levels.Count == 0)
                SetNear(layout, level ? inner.W : inner.H, Free(inner, layout.Side));
            else if (layout.HasLabels && !layout.Axis.IsValue)
            {
                if (layout.Dates != null)
                    FitDates(layout, level ? inner.W : inner.H, most);
                else if (NamesAt(layout))
                    FitNames(layout, level ? inner.W : inner.H, most, whole: true);
                else
                {
                    FitLabels(layout, level ? inner.W : inner.H);
                    if (!level && layout.Rotation == 0 && layout.Levels.Count == 0)
                        WrapVerticalLabels(layout, axes, width, inner.H);
                }
            }
            else if (layout.HasLabels)
                FitLabels(layout, 0);
            layout.Inside = LabelsInside(layout, axes);
            var depth = Depth(layout, depths) + LabelColumnGap;
            if (!layout.HasLabels || layout.Inside && !layout.Axis.IsValue)
                continue;
            if (!layout.Inside)
                Reach(layout.Side, layout.Axis.IsValue || double.IsPositiveInfinity(most) ? depth : Math.Min(depth, Free(inner, layout.Side)));
            var ends = layout.Axis.IsValue ? NumberReach(layout) : layout.NameStep != null || layout.Dates != null ? NamesReach(layout, inner.W, inner.H) : null;
            if (ends is var (beginning, end))
            {
                Reach(level ? "l" : "b", beginning + EdgeGap);
                Reach(level ? "r" : "t", end + EdgeGap);
            }
        }
        var labels = left;
        // The name of the last category in a table keeps 6 pt from the end of its column.
        if (table is { Apart: false, Header.Count: > 0 })
            Reach("r", (table.Header[table.Category.Axis.Reversed ? 0 : ^1].Max(line => Width(line, table.Style)) + 2 * EdgeGap - inner.W / table.Header.Count) / 2);
        if (table is { Apart: true })
        {
            var under = depths.TryGetValue("b", out var far) ? far + LabelColumnGap : 0;
            FitDataTable(table, inner.W, room.H, inner.W);
            (table.Top, table.Across) = (inner.Bottom + under, (inner.X, inner.Right));
            Reach("b", Math.Min(under + UnitGap + table.Height, Free(inner, "b") + 1.09));
        }
        if (table != null)
            Reach("l", column + (table.Apart ? EdgeGap : 2 * DataTableBleed));
        var box = new Box(inner.X - left, inner.Y - top, inner.W + left + right, inner.H + top + bottom);
        // Titles stand beside the labels, or over the names of the series; with a table by itself Excel seats them at the plot area without its labels and as if
        // that ended higher by the table.
        return (box, table switch
        {
            null => box,
            { Apart: true } => inner with { H = inner.H - table.Height - EdgeGap },
            _ => box with { X = inner.X - labels, W = box.W - left + labels },
        });
    }

    /// <summary>The room between a side of a plot area placed by hand and the edge of the chart.</summary>
    double Free(Box inner, string side) => side switch { "l" => inner.X, "r" => width - inner.Right, "t" => inner.Y, _ => height - inner.Bottom };

    /// <summary>How long names may be there if they begin so far from the plot area: as long as they are where they have no room at all, and in charts of LibreOffice always.</summary>
    double LabelRoom(Box inner, string side, double gap) => !near && Free(inner, side) - LabelColumnGap - gap is > 0 and var most ? most : double.PositiveInfinity;

    /// <summary>
    /// A box moved into the chart, and as large as that if it is larger. Where a plot area placed by hand has no room for its labels, it is laid out in the box
    /// it takes with them, as if that were placed (measured with those of <see cref="Labelled"/>).
    /// </summary>
    Box IntoChart(Box box)
    {
        var (wide, high) = (Math.Min(box.W, width), Math.Min(box.H, height));
        return new Box(Math.Clamp(box.X, 0, width - wide), Math.Clamp(box.Y, 0, height - high), wide, high);
    }

    /// <summary>
    /// The room of a radar's net and its names in a plot area placed by hand: one with its names keeps them 6 pt inside, as they stand from the edge of the chart, one without
    /// them stays where it is while they have room around it, and is laid out in the box it takes with them, moved into the chart, where they have not (measured in Excel:
    /// xlsx/print/c-placed).
    /// </summary>
    /// <param name="names">The names around the net, none where they are not shown.</param>
    /// <param name="numbers">The axis of the values.</param>
    /// <returns>The plot area without its names, or else the room with them.</returns>
    (Box? Inner, Box? Outer) PlacedNet(List<string> names, TextStyle style, AxisLayout numbers)
    {
        var (inner, outer) = (ManualPlot(), ManualOuterPlot());
        if (inner is { } plot && names.Count > 0)
        {
            var (beside, above) = (names.Max(name => Width(name, style)) + Ascent(style) / 3 - 3.13 + EdgeGap, NetMargin(style, 1) + EdgeGap);
            var whole = new Box(plot.X - beside, plot.Y - above, plot.W + 2 * beside, plot.H + 2 * above);
            if (IntoChart(whole) is var held && held != whole)
                (inner, outer) = (null, held);
        }
        if (outer is not { } area)
            return (inner, null);
        // Without names it keeps a third of their ascent, or half a line of the numbers above it.
        var (rest, over) = names.Count > 0 ? (EdgeGap, EdgeGap) : (Ascent(style) / 3, Math.Max(Ascent(style) / 3, numbers.HasLabels ? LineHeight(numbers.Style) / 2 : 0));
        return (null, new Box(area.X + rest, area.Y + over, Math.Max(1, area.W - 2 * rest), Math.Max(1, area.H - 2 * over)));
    }

    /// <summary>
    /// Seats the titles of axes and the labels of their units around a plot area that is placed by hand, with its labels, but inside the chart, over the labels if need be,
    /// and returns the room of an automatic one with the same places for its labels: 6 pt smaller on every side, since labels end 1.5 pt inside its edges, as they do
    /// beside a title, and names and numbers that reach beyond its ends as far from them as elsewhere from the edge of the chart (measured in Excel on
    /// 72 charts of columns, bars, lines and areas, flat and in space: xlsx/print/c-placed).
    /// </summary>
    Box Placed(Box area, List<AxisLayout> axes, List<(AxisLayout Axis, AxisTitle Title)> titles, Func<AxisLayout, string>? seen = null)
    {
        // The room is so large that the titles do not use it up, however small the area is.
        var open = area with { W = area.W + width, H = area.H + height };
        var left = SeatTitles(axes, open, titles, [], seen);
        foreach (var (layout, title) in titles)
        {
            title.Box = IntoChart((seen?.Invoke(layout) ?? layout.Axis.TitleSide) switch
            {
                "l" => title.Box with { X = title.Box.X - (left.X - area.X) },
                "r" => title.Box with { X = title.Box.X + (open.Right - left.Right) - width },
                "t" => title.Box with { Y = title.Box.Y - (left.Y - area.Y) },
                _ => title.Box with { Y = title.Box.Y + (open.Bottom - left.Bottom) - height },
            });
        }
        return new Box(area.X + EdgeGap, area.Y + EdgeGap, Math.Max(1, area.W - 2 * EdgeGap), Math.Max(1, area.H - 2 * EdgeGap));
    }
}
