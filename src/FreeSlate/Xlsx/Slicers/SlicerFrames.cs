using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Pivot;
using static FreeSlate.Xlsx.Slicers.SlicerMarkup;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// The markup of a slicer or a timeline: its entry in the sheet's part, and its object in the drawing as Excel 16 writes
/// it: a frame that names it for programs that know its kind, and for all others a shape that says what stands there.
/// </summary>
static class SlicerFrames
{
    static readonly XNamespace Xdr = DrawingMarkup.DrawingNamespace;
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace A16 = "http://schemas.microsoft.com/office/drawing/2014/main";

    /// <summary>What a program has to know that shows the frame: the prefix and the namespace of the version that brought the kind.</summary>
    static (string Prefix, string Namespace) Needs(FilterKind kind) => kind switch
    {
        FilterKind.TableSlicer => ("sle15", "http://schemas.microsoft.com/office/drawing/2012/slicer"),
        FilterKind.PivotSlicer => ("a14", "http://schemas.microsoft.com/office/drawing/2010/main"),
        _ => ("tsle", TimelineFrame),
    };

    static string Notice(Culture culture, FilterKind kind) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase)
        ? kind switch
        {
            FilterKind.TableSlicer => "Hier steht ein Datenschnitt einer Tabelle, den Excel seit 2013 zeigt.",
            FilterKind.PivotSlicer => "Hier steht ein Datenschnitt eines PivotTable-Berichts, den Excel seit 2010 zeigt.",
            _ => "Hier steht eine Zeitachse, die Excel seit 2013 zeigt.",
        }
        : kind switch
        {
            FilterKind.TableSlicer => "Here stands a slicer of a table, which Excel has shown since 2013.",
            FilterKind.PivotSlicer => "Here stands a slicer of a PivotTable report, which Excel has shown since 2010.",
            _ => "Here stands a timeline, which Excel has shown since 2013.",
        };

    public static XElement Object(Culture culture, FilterKind kind, int id, string name, (long X, long Y, long Width, long Height) box)
    {
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        var timeline = kind == FilterKind.Timeline;
        var (prefix, version) = Needs(kind);
        XNamespace own = timeline ? TimelineFrame : SlicerFrame;
        XElement Color(string color) => new(A + "solidFill", new XElement(A + "prstClr", new XAttribute("val", color)));
        XElement Off(long x, long y) => new(A + "off", new XAttribute("x", Text(x)), new XAttribute("y", Text(y)));
        XElement Ext(long width, long height) => new(A + "ext", new XAttribute("cx", Text(width)), new XAttribute("cy", Text(height)));

        var frame = new XElement(Xdr + "graphicFrame", new XAttribute("macro", ""),
            new XElement(Xdr + "nvGraphicFramePr",
                new XElement(Xdr + "cNvPr", new XAttribute("id", Text(id)), new XAttribute("name", name),
                    new XElement(A + "extLst", new XElement(A + "ext", new XAttribute("uri", "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"),
                        new XElement(A16 + "creationId", new XAttribute(XNamespace.Xmlns + "a16", A16.NamespaceName), new XAttribute("id", SlicerParts.NewUid()))))),
                new XElement(Xdr + "cNvGraphicFramePr")),
            new XElement(Xdr + "xfrm", Off(0, 0), Ext(0, 0)),
            new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", own.NamespaceName),
                new XElement(own + (timeline ? "timeslicer" : "slicer"), new XAttribute(XNamespace.Xmlns + (timeline ? "tsle" : "sle"), own.NamespaceName), new XAttribute("name", PivotMarkup.Encode(name))))));
        var shape = new XElement(Xdr + "sp", new XAttribute("macro", ""), new XAttribute("textlink", ""),
            new XElement(Xdr + "nvSpPr", new XElement(Xdr + "cNvPr", new XAttribute("id", "0"), new XAttribute("name", "")), new XElement(Xdr + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noTextEdit", "1")))),
            new XElement(Xdr + "spPr", new XElement(A + "xfrm", Off(box.X, box.Y), Ext(box.Width, box.Height)), new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")),
                Color("white"), new XElement(A + "ln", new XAttribute("w", "1"), Color("green"))),
            new XElement(Xdr + "txBody", new XElement(A + "bodyPr", new XAttribute("vertOverflow", "clip"), new XAttribute("horzOverflow", "clip")), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", culture.Name), new XAttribute("sz", "1100")), new XElement(A + "t", Notice(culture, kind))))));
        return new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
            new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + prefix, version), new XAttribute("Requires", prefix), frame), new XElement(Mc + "Fallback", shape));
    }

    /// <summary>A slicer's entry in the sheet's part.</summary>
    /// <param name="height">The height of an item in points.</param>
    /// <param name="level">The level of an OLAP hierarchy it shows.</param>
    public static XElement Slicer(string name, SlicerCache cache, string caption, double height, int level)
    {
        var element = new XElement(X14 + "slicer", new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute(Xr10 + "uid", SlicerParts.NewUid()), new XAttribute("cache", PivotMarkup.Encode(cache.Name)));
        if (caption.Length > 0)
            element.SetAttributeValue("caption", PivotMarkup.Encode(caption));
        if (cache.IsOlap)
            element.SetAttributeValue("level", PivotMarkup.Text(level));
        element.SetAttributeValue("rowHeight", PivotMarkup.Text((int)Math.Round(height * 12700)));
        return element;
    }

    /// <summary>A new timeline has tiles of months, or of the largest steps that make up a period chosen already (measured: quarters for a half year).</summary>
    public static XElement Timeline(string name, TimelineCache cache, string caption)
    {
        var level = PivotMarkup.Text((int)(cache.Steps ?? TimelineLevel.Months));
        var element = new XElement(X15 + "timeline", new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute(Xr10 + "uid", SlicerParts.NewUid()), new XAttribute("cache", PivotMarkup.Encode(cache.Name)),
            new XAttribute("caption", PivotMarkup.Encode(caption)));
        element.SetAttributeValue("level", level);
        element.SetAttributeValue("selectionLevel", level);
        return element;
    }
}
