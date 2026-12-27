using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>The parts of a slicer and of a timeline that a style gives a format.</summary>
public enum SlicerStylePart : byte
{
    /// <summary>The whole slicer or timeline: its ground, its frame and the font of all that says nothing of its own.</summary>
    Whole,

    /// <summary>The header with the caption, and the line below it.</summary>
    Header,

    // The buttons of a slicer.
    UnselectedItemWithData,
    UnselectedItemWithNoData,
    SelectedItemWithData,
    SelectedItemWithNoData,
    /// <summary>A button the mouse is over.</summary>
    HoveredUnselectedItemWithData,
    HoveredUnselectedItemWithNoData,
    HoveredSelectedItemWithData,
    HoveredSelectedItemWithNoData,

    /// <summary>The name of a timeline's period.</summary>
    SelectionLabel,
    /// <summary>The name of a timeline's level.</summary>
    TimeLevel,
    /// <summary>The labels of what the tiles belong to: the years above months.</summary>
    PeriodLabel1,
    /// <summary>The labels of the tiles.</summary>
    PeriodLabel2,
    /// <summary>The tiles of the period, and the others.</summary>
    SelectedTimeBlock,
    UnselectedTimeBlock,
    /// <summary>The room between the tiles of the period.</summary>
    SelectedTimeBlockSpace,
}

/// <summary>
/// The style of a slicer or of a timeline: a differential format for each of its parts, all of them over that of the
/// whole. Excel's own styles (<see cref="Names"/>, <see cref="TimelineNames"/>) are known by their names, the workbook's
/// own stand among <see cref="Stylesheet.SlicerStyles"/> and <see cref="Stylesheet.TimelineStyles"/>; it gets others by
/// <see cref="Workbook.AddSlicerStyle"/> and <see cref="Workbook.AddTimelineStyle"/>.
/// </summary>
public sealed class SlicerStyle
{
    internal SlicerStyle(string name, bool forTimelines) => (Name, ForTimelines) = (name, forTimelines);

    public string Name { get; }

    /// <summary>Whether the style is one of timelines; else it is one of slicers.</summary>
    public bool ForTimelines { get; }

    /// <summary>One of Excel's own styles; the workbook does not hold it.</summary>
    public bool Builtin { get; internal init; }

    internal static readonly int PartCount = Enum.GetValues<SlicerStylePart>().Length;

    readonly DifferentialFormat?[] formats = new DifferentialFormat?[PartCount];

    /// <summary>What the style makes of a part; null where it says nothing about it.</summary>
    public DifferentialFormat? this[SlicerStylePart part]
    {
        get => formats[(int)part];
        internal set => formats[(int)part] = value;
    }

    /// <summary>The formats' elements, as the file has them or as they are to be written; null for one of Excel's own styles.</summary>
    internal XElement?[] Markup { get; } = new XElement?[PartCount];

    /// <summary>The formats the workbook has the style among; null for one of Excel's own, and for one that was deleted.</summary>
    internal Stylesheet? Owner { get; set; }

    /// <summary>Whether the style says otherwise than the file.</summary>
    internal bool Changed { get; set; }

    /// <summary>Whether macros tell it as offered for what it is for: they can take that back.</summary>
    internal bool Offered { get; set; } = true;

    /// <summary>
    /// Changes how a part of the style looks: what the change leaves out stays as it was, and what the style never said
    /// about the part is as in the whole. With null the part has no format of its own any more. Slicers and timelines with
    /// the style are drawn in it at once.
    /// </summary>
    /// <param name="part">The part, one of those a slicer or a timeline has.</param>
    /// <param name="look">The font's color, style and size, the fill and the lines; null for none of them.</param>
    /// <exception cref="ArgumentException">Slicers, or timelines, do not have the part.</exception>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, which stay as they are: a copy of it can be changed.</exception>
    public void Format(SlicerStylePart part, FormatChange? look)
    {
        if (Builtin)
            throw new InvalidOperationException($"{Name} is one of Excel's own styles, which cannot be changed.");
        if (Owner is not { } owner)
            throw new InvalidOperationException($"The style {Name} is no longer part of the workbook.");
        if (part > SlicerStylePart.SelectedTimeBlockSpace || !Has(part, ForTimelines))
            throw new ArgumentException($"A {(ForTimelines ? "timeline" : "slicer")} has no such part.", nameof(part));
        look?.Check();
        owner.Format(this, part, look);
    }

    /// <summary>Whether a part is one of what the style is for: a slicer has no tiles, a timeline no buttons.</summary>
    internal static bool Has(SlicerStylePart part, bool timeline) => part <= SlicerStylePart.Header || part >= SlicerStylePart.SelectionLabel == timeline;

    /// <summary>The names of Excel's own styles for slicers, and of those for timelines.</summary>
    public static IReadOnlyList<string> Names => BuiltinSlicerStyles.Names;

    public static IReadOnlyList<string> TimelineNames => BuiltinSlicerStyles.TimelineNames;

    /// <summary>The style new slicers have where a workbook says nothing else, and that of new timelines.</summary>
    internal const string Usual = "SlicerStyleLight1", UsualTimeline = "TimeSlicerStyleLight1";

    public override string ToString() => Name;

    /// <summary>The names files have for the parts, in the order of <see cref="SlicerStylePart"/>; the first two are those of a table style's parts.</summary>
    static readonly string[] partNames =
    [
        "wholeTable", "headerRow", "unselectedItemWithData", "unselectedItemWithNoData", "selectedItemWithData", "selectedItemWithNoData",
        "hoveredUnselectedItemWithData", "hoveredUnselectedItemWithNoData", "hoveredSelectedItemWithData", "hoveredSelectedItemWithNoData",
        "selectionLabel", "timeLevel", "periodLabel1", "periodLabel2", "selectedTimeBlock", "unselectedTimeBlock", "selectedTimeBlockSpace",
    ];

    /// <summary>The name files have for a part.</summary>
    internal static string NameOf(SlicerStylePart part) => partNames[(int)part];

    /// <summary>The part a file names; null for one a slicer or a timeline has not.</summary>
    internal static SlicerStylePart? PartOf(string? name) => Array.IndexOf(partNames, name) is >= 0 and var at ? (SlicerStylePart)at : null;

    /// <summary>
    /// Takes the formats of the parts an element lists (tableStyleElement, slicerStyleElement, timelineStyleElement), by
    /// their places among the formats of its kind.
    /// </summary>
    internal void Take(IEnumerable<XElement> elements, IReadOnlyList<(DifferentialFormat Format, XElement Markup)> formats)
    {
        foreach (var element in elements)
        {
            if (PartOf((string?)element.Attribute("type")) is { } part && Has(part, ForTimelines) && PivotMarkup.Int(element, "dxfId") is { } index && (uint)index < (uint)formats.Count)
                (this[part], Markup[(int)part]) = (formats[index].Format, new XElement(formats[index].Markup));
        }
    }
}
