using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate;

// The workbook's own styles for slicers and timelines.
public sealed partial class Workbook
{
    /// <summary>
    /// Adds a style for slicers to the workbook, without any format or as a copy of another one; its parts get their
    /// formats by <see cref="SlicerStyle.Format"/>, slicers the style by <see cref="Slicer.StyleName"/>.
    /// </summary>
    /// <param name="name">The style's name, which no other style for tables, slicers or timelines has.</param>
    /// <param name="from">The style it begins as; one of Excel's own is <see cref="Xlsx.Styles.Stylesheet.SlicerStyle"/>("SlicerStyleDark2").</param>
    /// <exception cref="ArgumentException">The other style is one for timelines.</exception>
    /// <exception cref="InvalidOperationException">There is a style of the name already.</exception>
    public SlicerStyle AddSlicerStyle(string name, SlicerStyle? from = null) => Styles.AddSlicerStyle(name, from, timeline: false);

    /// <summary>Adds a style for timelines to the workbook, without any format or as a copy of another one.</summary>
    /// <param name="name">The style's name, which no other style for tables, slicers or timelines has.</param>
    /// <param name="from">The style it begins as.</param>
    /// <exception cref="ArgumentException">The other style is one for slicers.</exception>
    /// <exception cref="InvalidOperationException">There is a style of the name already.</exception>
    public SlicerStyle AddTimelineStyle(string name, SlicerStyle? from = null) => Styles.AddSlicerStyle(name, from, timeline: true);

    /// <summary>
    /// Deletes a style for slicers or timelines. Those that have it get the style new ones have, which is Excel's first
    /// again where it was this one (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, or none of the workbook's.</exception>
    public void DeleteSlicerStyle(SlicerStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        if (style.Builtin || style.Owner != Styles)
            throw new InvalidOperationException(style.Builtin ? $"{style.Name} is one of Excel's own styles, which stay." : $"The workbook has no style {style.Name}.");
        foreach (var sheet in sheets)
        {
            foreach (var slicer in sheet.Slicers.Where(s => !style.ForTimelines && string.Equals(s.StyleName, style.Name, StringComparison.OrdinalIgnoreCase)))
                slicer.Restyle(null);
            foreach (var timeline in sheet.Timelines.Where(t => style.ForTimelines && string.Equals(t.StyleName, style.Name, StringComparison.OrdinalIgnoreCase)))
                timeline.Restyle(null);
        }
        Styles.RemoveSlicerStyle(style);
    }

    /// <summary>The name of the style new slicers get. Those there are keep theirs.</summary>
    /// <exception cref="ArgumentException">There is no style of the name for slicers.</exception>
    public string DefaultSlicerStyle
    {
        get => Styles.DefaultSlicerStyle;
        set => SetDefault(value, DefaultSlicerStyle, timeline: false);
    }

    /// <summary>The name of the style new timelines get. Those there are keep theirs.</summary>
    /// <exception cref="ArgumentException">There is no style of the name for timelines.</exception>
    public string DefaultTimelineStyle
    {
        get => Styles.DefaultTimelineStyle;
        set => SetDefault(value, DefaultTimelineStyle, timeline: true);
    }

    void SetDefault(string name, string before, bool timeline)
    {
        ArgumentNullException.ThrowIfNull(name);
        if ((timeline ? Styles.TimelineStyle(name) : Styles.SlicerStyle(name)) is not { } style)
            throw new ArgumentException($"The workbook has no {(timeline ? "timeline" : "slicer")} style {name}.", nameof(name));
        if (string.Equals(name, before, StringComparison.OrdinalIgnoreCase))
            return;
        // A slicer that names no style has the one new ones got until now.
        var named = PivotMarkup.Encode(before);
        foreach (var sheet in sheets)
        {
            foreach (var slicer in sheet.Slicers.Where(s => !timeline && s.StyleName == null))
                slicer.Restyle(named);
            foreach (var shown in sheet.Timelines.Where(t => timeline && t.StyleName == null))
                shown.Restyle(named);
        }
        Styles.SetDefaultSlicerStyle(style.Name, timeline);
    }
}
