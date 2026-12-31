using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Where a click on an object leads, as files have it (ECMA-376 Part 1, 21.1.2.3.5): an a:hlinkClick of the object's
/// properties names a relationship of the drawing, to something outside, or to a place in the workbook as Excel writes
/// it: a target that is only the place behind a # and is not external (measured: Target="#'FY months'!A1").
/// </summary>
static class ObjectLinks
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>The link of an object's cNvPr or of a run's properties; null for none and for one that leads nowhere.</summary>
    public static ObjectLink? Read(OpcPackage package, string part, XElement? properties)
    {
        if (properties?.Element(A + "hlinkClick") is not { } link || (string?)link.Attribute(R + "id") is not { Length: > 0 } id || package.Relationship(part, id) is not { } relationship)
            return null;
        var (address, place) = (relationship.Target, (string?)null);
        if (address.IndexOf('#') is >= 0 and var at)
            (address, place) = (relationship.External ? address[..at] : "", address[(at + 1)..]);
        if (address.Length == 0 && string.IsNullOrEmpty(place))
            return null;
        return new ObjectLink(address.Length > 0 ? address : null, string.IsNullOrEmpty(place) ? null : place, (string?)link.Attribute("tooltip"));
    }

    /// <summary>Gives the properties of an object a link, or takes the one it has away (null).</summary>
    public static void Write(OpcPackage package, string part, XElement properties, ObjectLink? link)
    {
        var had = properties.Element(A + "hlinkClick");
        if (link == null)
        {
            had?.Remove();
            return;
        }
        var (address, place) = (link.Address?.Trim() ?? "", link.Location?.TrimStart('#') ?? "");
        // What follows a # is the place, as in the links of cells.
        if (place.Length == 0 && address.IndexOf('#') is >= 0 and var at)
            (address, place) = (address[..at], address[(at + 1)..]);
        if (address.Length > 2 && (address[1] == ':' && address[2] is '\\' or '/' || address.StartsWith(@"\\", StringComparison.Ordinal)))
            address = "file:///" + address;
        if (address.Length == 0 && place.Length == 0)
            throw new ArgumentException("A link leads to an address or to a place in the workbook.", nameof(link));
        if (!Openable.IsAddress(address))
            throw new ArgumentException($"'{address}' is no address: the name of its server holds a sign such names do not have.", nameof(link));
        var target = address.Replace(" ", "%20", StringComparison.Ordinal) + (place.Length > 0 ? "#" + place : "");
        var id = RangeEditor.AddRelationship(package, part, RangeEditor.HyperlinkType, target, address.Length > 0);
        var made = new XElement(A + "hlinkClick", new XAttribute(XNamespace.Xmlns + "r", R), new XAttribute(R + "id", id), string.IsNullOrEmpty(link.Tip) ? null : new XAttribute("tooltip", link.Tip));
        if (had != null)
            had.ReplaceWith(made);
        else
            properties.AddFirst(made);
    }

    /// <summary>Takes the relationships of links away that nothing in the drawing names any more.</summary>
    public static void Settle(OpcPackage package, string part, XElement root)
    {
        var links = package.Relationships(part).Where(r => r.Is("hyperlink")).ToList();
        if (links.Count == 0)
            return;
        var used = root.Descendants().Attributes().Where(a => a.Name.Namespace == R).Select(a => a.Value).ToHashSet(StringComparer.Ordinal);
        foreach (var link in links.Where(l => !used.Contains(l.Id)))
            RangeEditor.Unrelate(package, part, link.Id);
    }
}
