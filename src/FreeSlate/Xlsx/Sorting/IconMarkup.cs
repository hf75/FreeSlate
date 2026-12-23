using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// Filters and sorts by the icons conditional formats show, as Excel 16 writes and reads them (measured,
/// tests/corpus/xlsx/questions/filter/12-icons and sort/18-icons): an icon is named by its set and its number in it, the lowest
/// values' first (iconSet="3Arrows" iconId="0"), whichever rule shows it: one picked from another set by that set, one of a
/// set turned round by its place in the set. The same picture of another set is another icon. A filter by no icon names the
/// set 3Arrows and no number, a sort by no icon names nothing. The sets that came with Excel 2010 (3Stars, 3Triangles,
/// 5Boxes) stand in a choice for the programs that know them.
/// </summary>
static class IconMarkup
{
    static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    static readonly XNamespace X14 = Editing.SheetSections.X14;

    /// <summary>The filter of a column by an icon of a set, numbered from 1; by no icon where the set is null.</summary>
    /// <param name="inTable">In a table the choice has no filter for older programs, on a sheet one that keeps what is not empty.</param>
    public static XElement Filter(XNamespace main, string? set, int icon, bool inTable)
    {
        if (set == null)
            return new XElement(main + "iconFilter", new XAttribute("iconSet", "3Arrows"));
        Check(set, icon);
        XElement Named(XNamespace space) => new(space + "iconFilter", new XAttribute("iconSet", set), new XAttribute("iconId", Number(icon - 1)));
        if (!IconSetLook.IsNewer(set))
            return Named(main);
        return new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
            new XElement(Mc + "Choice", new XAttribute("Requires", "x14"), Named(X14)),
            inTable ? null : new XElement(Mc + "Fallback", new XElement(main + "customFilters", new XElement(main + "customFilter", new XAttribute("val", "")),
                new XElement(main + "customFilter", new XAttribute("operator", "notEqual"), new XAttribute("val", " ")))));
    }

    /// <summary>The test of a filter by an icon.</summary>
    public static Func<int, bool> Test(Worksheet sheet, int column, XElement filter)
    {
        var wanted = Of(filter);
        return row => sheet.Conditions.IconAt(row, column) == wanted;
    }

    /// <summary>The icon a filter or a sort names; null for none.</summary>
    public static CellIcon? Of(XElement element) =>
        int.TryParse((string?)element.Attribute("iconId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? new CellIcon((string?)element.Attribute("iconSet") ?? "3TrafficLights1", id) : null;

    /// <summary>Whether the program knows a choice (mc:Choice) by what it asks for.</summary>
    public static XElement? Chosen(XElement alternate) =>
        alternate.Elements().FirstOrDefault(e => e.Name.LocalName == "Choice" && ((string?)e.Attribute("Requires"))?.Split(' ', StringSplitOptions.RemoveEmptyEntries).All(p => p == "x14") == true)
        ?? alternate.Elements().FirstOrDefault(e => e.Name.LocalName == "Fallback");

    /// <summary>Puts all the conditions of a sort into a choice for newer programs, as Excel does where one of them names an icon of a newer set (measured).</summary>
    public static void Newer(XElement state)
    {
        var conditions = state.Elements().ToList();
        conditions.Remove();
        foreach (var element in conditions.DescendantsAndSelf())
            element.Name = X14 + element.Name.LocalName;
        state.SetAttributeValue(XNamespace.Xmlns + "x14", X14.NamespaceName);
        state.Add(new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
            new XElement(Mc + "Choice", new XAttribute("Requires", "x14"), conditions)));
    }

    /// <summary>An icon as it is named by a filter or a sort: one of a set there is.</summary>
    /// <exception cref="ArgumentException">There is no such icon.</exception>
    public static CellIcon? Named(string? set, int icon)
    {
        if (set == null)
            return null;
        Check(set, icon);
        return new CellIcon(set, icon - 1);
    }

    static void Check(string set, int icon)
    {
        if (!IconSetLook.Sets.Contains(set) || icon < 1 || icon > set[0] - '0')
            throw new ArgumentException($"There is no icon {icon.ToString(CultureInfo.InvariantCulture)} in a set {set}.", nameof(set));
    }

    static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);
}
