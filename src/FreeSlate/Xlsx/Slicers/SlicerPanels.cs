using System.Xml.Linq;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// The slicers and timelines among the objects of a sheet's drawing, by their places among them (Worksheet.Drawings): what
/// the painter draws in place of the shapes that stand there for programs that know none.
/// </summary>
sealed class SlicerPanels
{
    readonly Worksheet sheet;
    readonly Dictionary<int, (string Name, bool Timeline)> frames;

    SlicerPanels(Worksheet sheet, Dictionary<int, (string, bool)> frames) => (this.sheet, this.frames) = (sheet, frames);

    /// <summary>How the window that shows the sheet shows them; null on paper.</summary>
    public SlicerView? View { get; set; }

    /// <summary>The slicers and timelines of a drawing as its part has it, the alternatives not chosen yet; null for one without any.</summary>
    public static SlicerPanels? Read(Worksheet sheet, XDocument drawing)
    {
        Dictionary<int, (string, bool)>? frames = null;
        var index = -1;
        foreach (var anchor in drawing.Root?.Elements() ?? [])
        {
            if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor"))
                continue;
            index++;
            if ((anchor.Child("graphicFrame") ?? anchor.Child("AlternateContent").Children("Choice").Select(c => c.Child("graphicFrame")).FirstOrDefault(f => f != null)) is not { } frame
                || frame.Child("graphic").Child("graphicData") is not { } data)
                continue;
            var timeline = (string?)data.Attribute("uri") == SlicerMarkup.TimelineFrame;
            if ((timeline || (string?)data.Attribute("uri") == SlicerMarkup.SlicerFrame) && data.Child(timeline ? "timeslicer" : "slicer") is { } named && SlicerMarkup.Text(named, "name") is { } name)
                (frames ??= [])[index] = (name, timeline);
        }
        return frames == null ? null : new SlicerPanels(sheet, frames);
    }

    /// <summary>The slicer at a place among the drawing's objects; null where another object is, or the parts of the slicer are missing.</summary>
    public Slicer? Slicer(int index) => frames.TryGetValue(index, out var frame) && !frame.Timeline && sheet.Slicer(frame.Name) is { CacheOrNull: not null } slicer ? slicer : null;

    public Timeline? Timeline(int index) => frames.TryGetValue(index, out var frame) && frame.Timeline && sheet.Timeline(frame.Name) is { CacheOrNull: not null } timeline ? timeline : null;

    /// <summary>Whether a slicer or a timeline stands at a place among the drawing's objects.</summary>
    public bool Has(int index) => frames.ContainsKey(index);
}

/// <summary>What a window knows of the slicers and timelines it shows beside what the file says.</summary>
sealed class SlicerView
{
    /// <summary>The slicers whose button for several items is pressed: a click then adds an item or takes it away.</summary>
    public HashSet<string> Several { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Where slicers and timelines were scrolled to in the window, and what the file said then: another word of the file counts again.</summary>
    readonly Dictionary<string, (int File, int Row)> rows = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, (DateTime? File, DateTime Day)> days = new(StringComparer.OrdinalIgnoreCase);

    public int? Row(Slicer slicer) => rows.TryGetValue(slicer.Name, out var at) && at.File == slicer.FirstItem ? at.Row : null;

    public void Scroll(Slicer slicer, int row) => rows[slicer.Name] = (slicer.FirstItem, row);

    public DateTime? Day(Timeline timeline) => days.TryGetValue(timeline.Name, out var at) && at.File == timeline.ScrollPosition ? at.Day : null;

    public void Scroll(Timeline timeline, DateTime day) => days[timeline.Name] = (timeline.ScrollPosition, day);

    /// <summary>The object the mouse is over, by its place among the sheet's, and where it is; -1 for none.</summary>
    public (int Index, double X, double Y) Pointer { get; set; } = (-1, 0, 0);

    /// <summary>The slicer whose item was clicked last, and the caption of that: where a click with Shift begins.</summary>
    public (string Slicer, string Item)? Clicked { get; set; }
}
