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

    /// <summary>Where the parts of a slicer lie whose box begins and ends at places of the device.</summary>
    public static SlicerLayout Layout(SheetDevice device, Stylesheet styles, Slicer slicer, double left, double top, double right, double bottom, double stretch, SlicerView? view) =>
        new(device, slicer, slicer.Items.Count, Points(styles, Of(styles, StyleOf(slicer, styles), SlicerStylePart.Header, device.OnPaper).Font), left, top, right, bottom, stretch, view?.Row(slicer));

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
    public static double Header(Stylesheet styles, Timeline timeline) => Math.Floor(TimelineLayout.HeaderHeight(Of(styles, StyleOf(timeline, styles), SlicerStylePart.Header).Font.Size));

    public static TimelineLayout Layout(SheetDevice device, Stylesheet styles, Timeline timeline, double left, double top, double right, double bottom, SlicerView? view)
    {
        var style = StyleOf(timeline, styles);
        return new TimelineLayout(device, timeline, timeline.Cache.Bounds,
            new TimelineLayout.Fonts(Size(SlicerStylePart.Header), Size(SlicerStylePart.SelectionLabel), Size(SlicerStylePart.TimeLevel), Size(SlicerStylePart.PeriodLabel1), Size(SlicerStylePart.PeriodLabel2)),
            left, top, right, bottom, view?.Day(timeline));

        double Size(SlicerStylePart part) => Of(styles, style, part).Font.Size;
    }
}
