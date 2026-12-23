using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Styles;

// The styles of slicers and timelines: each is a table style by its name, with the formats of the whole and of the
// header, and an entry of that name in an extension with those of its other parts ([MS-XLSX] 2.6.81, 2.6.119).
public sealed partial class Stylesheet
{
    readonly List<SlicerStyle> slicerStyles = [], timelineStyles = [];

    /// <summary>The styles for slicers the workbook brings itself.</summary>
    public IReadOnlyList<SlicerStyle> SlicerStyles => slicerStyles;

    /// <summary>The styles for timelines the workbook brings itself.</summary>
    public IReadOnlyList<SlicerStyle> TimelineStyles => timelineStyles;

    /// <summary>The name of the style new slicers get, and of that new timelines get.</summary>
    public string DefaultSlicerStyle { get; private set; } = Slicers.SlicerStyle.Usual;

    public string DefaultTimelineStyle { get; private set; } = Slicers.SlicerStyle.UsualTimeline;

    /// <summary>A style for slicers by its name, the workbook's or Excel's own; null for a name neither has.</summary>
    public SlicerStyle? SlicerStyle(string name) => slicerStyles.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) ?? BuiltinSlicerStyles.Find(name, timeline: false);

    /// <summary>A style for timelines by its name, the workbook's or Excel's own; null for a name neither has.</summary>
    public SlicerStyle? TimelineStyle(string name) => timelineStyles.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) ?? BuiltinSlicerStyles.Find(name, timeline: true);

    /// <summary>Reads the styles of slicers and timelines from the extensions of the styles part.</summary>
    void ReadSlicerStyles(XElement root)
    {
        if (Child(root, "extLst") is not { } extensions)
            return;
        var tables = Children(root, "tableStyles", "tableStyle").ToList();
        List<(DifferentialFormat, XElement)> formats = [], timelineFormats = [];
        foreach (var extension in extensions.Elements())
        {
            foreach (var list in extension.Elements().Where(e => e.Name.LocalName == "dxfs"))
                (list.Name.Namespace == SlicerMarkup.X15 ? timelineFormats : formats).AddRange(list.Elements().Where(e => e.Name.LocalName == "dxf").Select(e => (ReadDifferential(e), e)));
        }
        var general = new Lazy<List<(DifferentialFormat, XElement)>>(() => [.. differentialFormats.Zip(Children(root, "dxfs", "dxf"))]);
        foreach (var extension in extensions.Elements())
        {
            foreach (var list in extension.Elements())
            {
                if (list.Name.LocalName == "slicerStyles")
                {
                    DefaultSlicerStyle = (string?)list.Attribute("defaultSlicerStyle") is { Length: > 0 } name ? name : DefaultSlicerStyle;
                    Read(list, "slicerStyle", slicerStyles, formats, timeline: false);
                }
                else if (list.Name.LocalName == "timelineStyles")
                {
                    DefaultTimelineStyle = (string?)list.Attribute("defaultTimelineStyle") is { Length: > 0 } name ? name : DefaultTimelineStyle;
                    Read(list, "timelineStyle", timelineStyles, timelineFormats, timeline: true);
                }
            }
        }

        void Read(XElement list, string entry, List<SlicerStyle> styles, List<(DifferentialFormat, XElement)> own, bool timeline)
        {
            foreach (var element in list.Elements().Where(e => e.Name.LocalName == entry))
            {
                var style = new SlicerStyle((string?)element.Attribute("name") ?? "", timeline) { Owner = this };
                if (tables.Find(t => string.Equals((string?)t.Attribute("name"), style.Name, StringComparison.OrdinalIgnoreCase)) is { } table)
                    style.Take(table.Elements(), general.Value);
                style.Take(element.Descendants().Where(e => e.Name.LocalName == entry + "Element"), own);
                styles.Add(style);
            }
        }
    }
}
