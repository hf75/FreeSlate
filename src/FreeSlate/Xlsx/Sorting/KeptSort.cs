using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>A sort as files keep it (sortState), read: the cells sorted without their headers, and the keys, each with the cells it was given by.</summary>
sealed record KeptSort(RangeRef Range, bool Columns, bool MatchCase, IReadOnlyList<(RangeRef Cells, SortField Field)> Keys)
{
    /// <summary>Reads the markup; null where there is none or it names no cells.</summary>
    public static KeptSort? Read(Workbook book, XElement? state)
    {
        if (state == null || !RangeRef.TryParse((string?)state.Attribute("ref"), out var range))
            return null;
        var columns = Flag(state, "columnSort");
        var keys = new List<(RangeRef, SortField)>();
        // Where a condition names an icon of a newer set all of them stand in a choice for newer programs.
        var conditions = state.Elements().SelectMany(e => e.Name.LocalName == "AlternateContent" ? IconMarkup.Chosen(e)?.Elements() ?? [] : [e]);
        foreach (var condition in conditions.Where(e => e.Name.LocalName == "sortCondition").Take(Sorter.MostKeys))
        {
            if (!RangeRef.TryParse((string?)condition.Attribute("ref"), out var cells))
                continue;
            var on = (string?)condition.Attribute("sortBy") switch { "cellColor" => SortOn.CellColor, "fontColor" => SortOn.FontColor, "icon" => SortOn.Icon, _ => SortOn.Values };
            keys.Add((cells, new SortField(columns ? cells.Row : cells.Column, Flag(condition, "descending"))
            {
                On = on,
                Color = on is SortOn.CellColor or SortOn.FontColor ? Color(book.Styles, condition, on) : null,
                IconSet = on == SortOn.Icon ? (string?)condition.Attribute("iconSet") : null,
                Icon = on == SortOn.Icon && Whole(condition, "iconId") is { } icon ? icon + 1 : 0,
                CustomOrder = (string?)condition.Attribute("customList") is { Length: > 0 } list ? list.Split(',') : null,
            }));
        }
        return new KeptSort(range, columns, Flag(state, "caseSensitive"), keys);
    }

    /// <summary>The markup of the sort a table keeps, behind its filter or in it; null where it keeps none.</summary>
    public static XElement? Markup(Table table)
    {
        var root = table.Part is { } part ? table.Sheet.Workbook.Package.ReadXml(part).Root : null;
        return root?.Elements().FirstOrDefault(e => e.Name.LocalName == "sortState")
            ?? root?.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter")?.Elements().FirstOrDefault(e => e.Name.LocalName == "sortState");
    }

    static uint? Color(Stylesheet styles, XElement condition, SortOn on)
    {
        if (Whole(condition, "dxfId") is not { } id || id >= styles.DifferentialFormats.Count)
            return null;
        var look = styles.DifferentialFormats[id];
        var color = on == SortOn.FontColor ? look.FontColor : look.Fill is { Pattern: not FillPattern.None } fill ? fill.Foreground ?? fill.Background : null;
        return color is { Kind: not ColorKind.Automatic } given ? styles.Resolve(given) : null;
    }

    static bool Flag(XElement element, string name) => (string?)element.Attribute(name) is "1" or "true";

    static int? Whole(XElement element, string name) => int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : null;
}
