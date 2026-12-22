using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Reading and writing the attributes and children of pivot parts as the schema has them: flags with their defaults,
/// numbers, and children put in the place the schema's sequence gives them, so that a part the engine changes keeps
/// everything it does not know and stays in the order Excel reads.
/// </summary>
static class PivotMarkup
{
    /// <summary>A flag: "1" or "true" is set, "0" or "false" is not, anything else the schema's default.</summary>
    public static bool Flag(XElement element, string name, bool fallback) => (string?)element.Attribute(name) switch
    {
        "1" or "true" => true,
        "0" or "false" => false,
        _ => fallback,
    };

    /// <summary>
    /// Sets a flag: written as Excel writes it ("1", "0") where the element has it or it differs from the default, left
    /// out where it is the default and the element did not have it.
    /// </summary>
    public static void SetFlag(XElement element, string name, bool value, bool fallback)
    {
        if (element.Attribute(name) == null && value == fallback)
            return;
        element.SetAttributeValue(name, value ? "1" : "0");
    }

    public static int? Int(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    public static uint? UInt(XElement element, string name) =>
        uint.TryParse((string?)element.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    public static double? Double(XElement element, string name) =>
        double.TryParse((string?)element.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;

    public static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);

    public static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>A text from the file, with the escapes files write for characters XML cannot hold (_x000D_) turned back.</summary>
    public static string? Decode(string? text) => text == null ? null : Strings.XString.Decode(text);

    /// <summary>A text as a file writes it: characters XML cannot hold as escapes.</summary>
    public static string Encode(string text) => Strings.XString.NeedsEncoding(text) ? Strings.XString.Encode(text) : text;

    /// <summary>A child of an element, made where it has none and put where the schema's sequence of children places it.</summary>
    public static XElement Child(XElement parent, string name, string[] order)
    {
        var ns = parent.Name.Namespace;
        if (parent.Element(ns + name) is { } existing)
            return existing;
        var made = new XElement(ns + name);
        Place(parent, made, order);
        return made;
    }

    /// <summary>Puts a new child where the schema's sequence of children places it: after the last one before it in the sequence.</summary>
    public static void Place(XElement parent, XElement child, string[] order)
    {
        var rank = Array.IndexOf(order, child.Name.LocalName);
        XElement? after = null;
        foreach (var existing in parent.Elements())
        {
            var other = Array.IndexOf(order, existing.Name.LocalName);
            if (other >= 0 && other <= rank)
                after = existing;
        }
        if (after != null)
            after.AddAfterSelf(child);
        else if (parent.Elements().FirstOrDefault(e => Array.IndexOf(order, e.Name.LocalName) > rank) is { } before)
            before.AddBeforeSelf(child);
        else
            parent.Add(child);
    }

    /// <summary>Replaces a child, or takes it away (null), keeping its place among the others.</summary>
    public static void Replace(XElement parent, string name, XElement? with, string[] order)
    {
        var ns = parent.Name.Namespace;
        var existing = parent.Element(ns + name);
        if (existing != null)
        {
            if (with == null)
                existing.Remove();
            else
                existing.ReplaceWith(with);
        }
        else if (with != null)
            Place(parent, with, order);
    }

    /// <summary>The children of a pivot table definition in the schema's order.</summary>
    public static readonly string[] TableOrder =
    [
        "location", "pivotFields", "rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields", "formats",
        "conditionalFormats", "chartFormats", "pivotHierarchies", "pivotTableStyleInfo", "filters", "rowHierarchiesUsage",
        "colHierarchiesUsage", "extLst",
    ];

    /// <summary>The children of a pivot field.</summary>
    public static readonly string[] FieldOrder = ["items", "autoSortScope", "extLst"];

    /// <summary>The children of a cache definition.</summary>
    public static readonly string[] CacheOrder =
    [
        "cacheSource", "cacheFields", "cacheHierarchies", "kpis", "tupleCache", "calculatedItems", "calculatedMembers", "dimensions",
        "measureGroups", "maps", "extLst",
    ];

    /// <summary>The children of a cache field.</summary>
    public static readonly string[] CacheFieldOrder = ["sharedItems", "fieldGroup", "mpMap", "extLst"];
}
