using FreeSlate.Text;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>What the styles make of the parts of slicers and timelines, and where these parts lie with it.</summary>
static class SlicerFormats
{
    /// <summary>The style a slicer is drawn in: its own, the one the workbook has for new slicers, or Excel's first where there is none of the name.</summary>
    public static SlicerStyle StyleOf(Slicer slicer, Stylesheet styles) =>
        (slicer.StyleName is { } name ? styles.SlicerStyle(name) : null) ?? styles.SlicerStyle(styles.DefaultSlicerStyle) ?? styles.SlicerStyle(SlicerStyle.Usual)!;

    public static SlicerStyle StyleOf(Timeline timeline, Stylesheet styles) =>
        (timeline.StyleName is { } name ? styles.TimelineStyle(name) : null) ?? styles.TimelineStyle(styles.DefaultTimelineStyle) ?? styles.TimelineStyle(SlicerStyle.UsualTimeline)!;

    /// <summary>
    /// What a style makes of a part: its format over that of the whole, side by side also for the lines around it, and over
    /// both that of the button the mouse is over. The name of a font shows on paper only.
    /// </summary>
    public static CellFormat Of(Stylesheet styles, SlicerStyle style, SlicerStylePart part, bool paper, SlicerStylePart? over = null, double? size = null)
    {
        var overlay = new FormatOverlay();
        if (over is { } hovered && style[hovered] is { } first)
            overlay.Take(first);
        if (style[part] is { } own)
            overlay.Take(own);
        if (part != SlicerStylePart.Whole && style[SlicerStylePart.Whole] is { } whole)
            overlay.Take(whole);
        var usual = styles.DefaultFont;
        var format = overlay.Over(new CellFormat(styles) { Font = usual with { Color = null, Size = size ?? usual.Size } });
        if (!paper)
            format.Font = format.Font with { Name = usual.Name, Scheme = usual.Scheme, Family = usual.Family, Charset = usual.Charset };
        return format;
    }

    /// <summary>
    /// What a timeline's style makes of a part. The caption has 11 points, the period 10 and all else 9 where the style
    /// says nothing of it, whatever the font of the workbook is (measured: a style all of whose parts were cleared).
    /// </summary>
    public static CellFormat Of(Stylesheet styles, SlicerStyle style, SlicerStylePart part) =>
        Of(styles, style, part, paper: false, size: part switch { SlicerStylePart.Header => 11, SlicerStylePart.SelectionLabel => 10, _ => 9 });

    /// <summary>Where the parts of a slicer lie whose box begins and ends at places of the device; the cells of a window's pane begin in the pixels given.</summary>
    public static SlicerLayout Layout(SheetDevice device, Stylesheet styles, Slicer slicer, double left, double top, double right, double bottom, double stretch, (int X, int Y) cells, SlicerView? view) =>
        new(device, slicer, slicer.Items.Count, Points(styles, Of(styles, StyleOf(slicer, styles), SlicerStylePart.Header, device.OnPaper).Font), left, top, right, bottom, stretch, cells, view?.Row(slicer));

    /// <summary>The height of a slicer's header down to its line, in pixels at 100 percent.</summary>
    public static double Header(Stylesheet styles, Slicer slicer) => SlicerLayout.HeaderHeight(Points(styles, Of(styles, StyleOf(slicer, styles), SlicerStylePart.Header, paper: false).Font));

    /// <summary>The whole points a line of a font is high (<see cref="SlicerLayout.Points"/>).</summary>
    public static int Points(Stylesheet styles, CellFont font) => SlicerLayout.Points(PrintMetrics.Font(PrintMetrics.FamilyOf(font, styles), font.Family, font.Bold, font.Italic).Data, font.Size);

    /// <summary>
    /// The height of a new slicer, and that of its items, by the workbook's font in the sizes its usual style gives the header
    /// and the items chosen, or the whole (measured: 333.75 and 34 points for a whole of 20 points, 213.75 and 19 for such a
    /// header, 318.75 and 34 for such items chosen; the size of those not chosen, and the name of a font, make no difference).
    /// </summary>
    public static (double Height, double Row) Usual(Stylesheet styles)
    {
        var style = styles.SlicerStyle(styles.DefaultSlicerStyle);
        int Lines(SlicerStylePart part) => Points(styles, styles.DefaultFont with { Size = style?[part]?.FontSize ?? style?[SlicerStylePart.Whole]?.FontSize ?? styles.DefaultFont.Size });
        var items = Lines(SlicerStylePart.SelectedItemWithData);
        return (SlicerLayout.UsualHeight(Lines(SlicerStylePart.Header), items), SlicerLayout.UsualRow(items));
    }

    /// <summary>The height of a new timeline (<see cref="TimelineLayout.UsualHeight"/>).</summary>
    public static double UsualTimeline(Stylesheet styles)
    {
        var style = styles.TimelineStyle(styles.DefaultTimelineStyle);
        double? Size(SlicerStylePart part) => style?[part]?.FontSize;
        return TimelineLayout.UsualHeight(Size(SlicerStylePart.Header), Size(SlicerStylePart.SelectionLabel), Size(SlicerStylePart.TimeLevel), Size(SlicerStylePart.PeriodLabel1), Size(SlicerStylePart.PeriodLabel2));
    }

    /// <summary>The height of a timeline's header in pixels at 100 percent.</summary>
    public static double Header(Stylesheet styles, Timeline timeline) => Math.Floor(TimelineLayout.HeaderHeight(timeline.Caption.Length > 0 ? Of(styles, StyleOf(timeline, styles), SlicerStylePart.Header).Font.Size : 0));

    /// <summary>
    /// The width of a timeline's tiles of a level in pixels at 100 percent: twice the whole pixels of the widest label and 3
    /// more, months as the culture writes them and not in capitals (measured from 5 to 20 points and in bold: months are 34, 42
    /// and 88 wide for 7, 9 and 20 points, 44 for 9 points in bold, "Nov" being the widest in German). Excel does so when it
    /// opens a workbook: where a style is changed later, the tiles stay as they were until then, ours follow it.
    /// </summary>
    public static double TileWidth(Stylesheet styles, Timeline timeline, TimelineLevel level)
    {
        var font = Of(styles, StyleOf(timeline, styles), SlicerStylePart.PeriodLabel2).Font;
        var data = TimeFont(font).Data;
        return 2 * Math.Floor(TimelineWords.For(timeline.Sheet.Workbook.Culture).Sample(level).Max(t => data.Width(t, kerning: false)) * font.Size * 96 / 72 + 3);
    }

    /// <summary>The font of a timeline's texts, whatever the workbook's is.</summary>
    public static ResolvedFont TimeFont(CellFont font) => PrintMetrics.Font("Aptos Narrow", 2, font.Bold, font.Italic);

    /// <summary>Where the parts of a timeline lie whose box begins and ends at places of the device, as those of a slicer.</summary>
    public static TimelineLayout Layout(SheetDevice device, Stylesheet styles, Timeline timeline, double left, double top, double right, double bottom, (int X, int Y) cells, SlicerView? view)
    {
        var style = StyleOf(timeline, styles);
        return new TimelineLayout(device, timeline, timeline.Cache.Bounds,
            new TimelineLayout.Fonts(timeline.Caption.Length > 0 ? Size(SlicerStylePart.Header) : 0, Size(SlicerStylePart.SelectionLabel), Size(SlicerStylePart.TimeLevel), Size(SlicerStylePart.PeriodLabel1), Size(SlicerStylePart.PeriodLabel2)),
            TileWidth(styles, timeline, timeline.Level), left, top, right, bottom, cells, view?.Day(timeline));

        double Size(SlicerStylePart part) => Of(styles, style, part).Font.Size;
    }
}
