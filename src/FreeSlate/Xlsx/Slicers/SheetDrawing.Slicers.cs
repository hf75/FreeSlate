using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

public sealed partial class SheetDrawing
{
    /// <summary>The name of what a frame stands for, by the kind of its data; null for other objects.</summary>
    string? Framed(string uri, string element) =>
        Shape.Name.LocalName == "graphicFrame" && Data() is { } data && (string?)data.Attribute("uri") == uri && data.Child(element) is { } named ? SlicerMarkup.Text(named, "name") : null;

    internal string? SlicerName => Framed(SlicerMarkup.SlicerFrame, "slicer");

    internal string? TimelineName => Framed(SlicerMarkup.TimelineFrame, "timeslicer");

    /// <summary>The slicer of an object that is one; null for others.</summary>
    public Slicer? Slicer => SlicerName is { } name ? Sheet.Slicer(name) : null;

    /// <summary>The timeline of an object that is one; null for others.</summary>
    public Timeline? Timeline => TimelineName is { } name ? Sheet.Timeline(name) : null;
}
