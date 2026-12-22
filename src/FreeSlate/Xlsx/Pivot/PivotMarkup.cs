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

    static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /// <summary>
    /// Sets an attribute of an element's extension of Excel 2010 (extLst, the ext of a uri, one child of it), all of them
    /// made where they are missing; null takes the attribute away, and what is empty then.
    /// </summary>
    public static void SetExtension(XElement parent, string uri, string name, string attribute, string? value, string[] order)
    {
        var ns = parent.Name.Namespace;
        var ext = parent.Element(ns + "extLst")?.Elements(ns + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase));
        if (value == null)
        {
            if (ext?.Element(X14 + name) is not { } element)
                return;
            element.SetAttributeValue(attribute, null);
            if (element.HasAttributes || element.HasElements)
                return;
            element.Remove();
            if (!ext.HasElements)
                ext.Remove();
            if (parent.Element(ns + "extLst") is { HasElements: false } empty)
                empty.Remove();
            return;
        }
        if (ext == null)
        {
            ext = new XElement(ns + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName));
            Child(parent, "extLst", order).Add(ext);
        }
        if (ext.Element(X14 + name) is not { } made)
        {
            made = new XElement(X14 + name);
            ext.Add(made);
        }
        made.SetAttributeValue(attribute, value);
    }

    /// <summary>
    /// Has a data field show its values in a way: with the attributes Excel writes for it, the newer ways in its extension;
    /// shares are shown as percentages, as Excel does.
    /// </summary>
    public static void SetShowAs(XElement data, PivotShowAs kind, int baseField, int baseItem)
    {
        data.SetAttributeValue("showDataAs", kind switch
        {
            PivotShowAs.Difference => "difference",
            PivotShowAs.Percent => "percent",
            PivotShowAs.PercentDifference => "percentDiff",
            PivotShowAs.RunningTotal => "runTotal",
            PivotShowAs.PercentOfRow => "percentOfRow",
            PivotShowAs.PercentOfColumn => "percentOfCol",
            PivotShowAs.PercentOfTotal => "percentOfTotal",
            PivotShowAs.Index => "index",
            _ => null,
        });
        SetExtension(data, "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}", "dataField", "pivotShowAs", kind switch
        {
            PivotShowAs.PercentOfParent => "percentOfParent",
            PivotShowAs.PercentOfParentRow => "percentOfParentRow",
            PivotShowAs.PercentOfParentColumn => "percentOfParentCol",
            PivotShowAs.PercentOfRunningTotal => "percentOfRunningTotal",
            PivotShowAs.RankAscending => "rankAscending",
            PivotShowAs.RankDescending => "rankDescending",
            _ => null,
        }, ["extLst"]);
        data.SetAttributeValue("baseField", Text(baseField));
        data.SetAttributeValue("baseItem", Text(baseItem));
        var share = kind is not (PivotShowAs.Normal or PivotShowAs.Difference or PivotShowAs.RunningTotal or PivotShowAs.Index or PivotShowAs.RankAscending or PivotShowAs.RankDescending);
        if (share)
            data.SetAttributeValue("numFmtId", "10");
        else if ((string?)data.Attribute("numFmtId") == "10")
            data.SetAttributeValue("numFmtId", null);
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
