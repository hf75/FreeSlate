using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Ods;

/// <summary>What of a file the drawings and cell formats of a workbook were made of, noted while it is read (see <see cref="OdfMerge"/>).</summary>
sealed class OdsMarks
{
    /// <summary>Whether the file is only held against a workbook: what its formulas come to that it gives no value of is not worked out then.</summary>
    public bool Checks { get; init; }

    /// <summary>The shapes of the file, by the table they stand in and the number the drawing made of them has there: each its place among all elements of the content.</summary>
    readonly Dictionary<(int Table, string Id), string> shapes = [];

    /// <summary>The cell formats by the styles of the file they were made of.</summary>
    public IReadOnlyDictionary<string, int> Formats { get; private set; } = new Dictionary<string, int>();

    public void Know(IReadOnlyDictionary<string, int> formats) => Formats = formats;

    public void Made(int table, string id, string number) => shapes.TryAdd((table, id), number);

    /// <summary>The shape of the file a drawing of a sheet was made of; null for one that is new.</summary>
    public string? Of(Worksheet sheet, string id) => sheet.Origin is { } origin ? shapes.GetValueOrDefault((origin.Table, id)) : null;

    /// <summary>Gives the shapes in an element their places among all elements of the document.</summary>
    /// <param name="first">The element's own place.</param>
    public static void Number(XElement element, int first)
    {
        foreach (var each in element.DescendantsAndSelf())
        {
            if (Counts(each))
                each.SetAttributeValue(OdfMarks.Number, first.ToString(CultureInfo.InvariantCulture));
            first++;
        }
    }

    /// <summary>Whether an element is a shape, which gets a number.</summary>
    static bool Counts(XElement element) => element.Name.Namespace == OdfNs.Dr3d ? element.Name.LocalName == "scene"
        : element.Name.Namespace == OdfNs.Draw && element.Name.LocalName is "frame" or "g" or "rect" or "line" or "polyline" or "polygon" or "regular-polygon" or "path" or "circle" or "ellipse" or "connector"
            or "caption" or "measure" or "custom-shape" or "page-thumbnail" or "control";
}
