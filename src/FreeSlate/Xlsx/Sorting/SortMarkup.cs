using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// The sort a sheet keeps in its file (sortState), as Excel writes it after a sort (measured,
/// tests/corpus/xlsx/questions/sort): the range sorted without its headers (A2:B4 for A1:B4 with headers), cut to the
/// sheet's cells (A1:B4 for A1:B1048576); columnSort where columns were sorted, caseSensitive with match case; a
/// condition for each key over the range as it was given, headers and all (A1:A4, A1:A1048576), descending where it
/// is, with the custom list's items joined by commas, a sort by a color naming a differential format of that color
/// (see <see cref="ColorFormats"/>), one by an icon naming it (see <see cref="IconMarkup"/>). A range that holds no cells is
/// not sorted and keeps none. A key by a field of entities is a condition of Excel's extensions, each in a list of
/// extensions of its own.
/// </summary>
static class SortMarkup
{
    /// <summary>The extension with a condition by a field of rich values, as Excel 16 writes it (measured).</summary>
    const string RichSortUri = "{0FC57C36-975A-43D2-8416-536B9B585D1B}";

    static readonly XNamespace Rich = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";

    /// <summary>The conditions of a sort: its own, and those by a field of rich values in its extensions.</summary>
    internal static IEnumerable<XElement> Conditions(XElement sort) => sort.Elements().SelectMany(e => e.Name.LocalName switch
    {
        "sortCondition" => [e],
        "extLst" => e.Descendants().Where(d => d.Name.LocalName == "richSortCondition"),
        _ => Enumerable.Empty<XElement>(),
    });

    /// <summary>Takes a condition out of a sort, with the extension that holds nothing besides.</summary>
    internal static void Remove(XElement condition)
    {
        var holder = condition.Parent;
        condition.Remove();
        while (holder is { HasElements: false, Name.LocalName: "ext" or "extLst" })
        {
            var outer = holder.Parent;
            holder.Remove();
            holder = outer;
        }
    }

    /// <param name="classic">A sort as Excel's Range.Sort writes it (the one that guesses headers): each condition names the key's first cell (A1).</param>
    public static void Write(Worksheet sheet, RangeRef data, RangeRef given, SortField[] keys, bool matchCase, bool rows, bool classic = false)
    {
        sheet.Sections.RemoveAll(s => s.Name == "sortState");
        RangeEditor.Insert(sheet, "sortState", State(sheet, data, given, keys, matchCase, rows, classic).ToString(SaveOptions.DisableFormatting));
    }

    /// <summary>
    /// The sort of a table, in the table's part behind its filter; its conditions cover the column with the headers and
    /// the totals (measured: B1:B22 of a table A1:F22 with totals).
    /// </summary>
    public static void Write(Table table, RangeRef data, SortField[] keys, bool matchCase)
    {
        var package = table.Sheet.Workbook.Package;
        var document = package.ReadXml(table.Part!);
        var root = document.Root!;
        root.Elements().Where(e => e.Name.LocalName == "sortState").Remove();
        var state = State(table.Sheet, data, table.Range, keys, matchCase, rows: true, classic: false);
        if (root.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter)
            filter.AddAfterSelf(state);
        else
            root.AddFirst(state);
        package.Replace(table.Part!, FreeSlate.Xlsx.PackageParts.Bytes(document));
    }

    /// <summary>The element of a sort (sortState).</summary>
    public static XElement State(Worksheet sheet, RangeRef data, RangeRef given, SortField[] keys, bool matchCase, bool rows, bool classic)
    {
        var main = XNamespace.Get(sheet.MainNamespace);
        var state = new XElement(main + "sortState");
        if (!rows)
            state.SetAttributeValue("columnSort", "1");
        if (matchCase)
            state.SetAttributeValue("caseSensitive", "1");
        state.SetAttributeValue("ref", data.ToMarkup());
        var newer = false;
        foreach (var key in keys)
        {
            var line = rows ? given with { Column = key.Index, LastColumn = key.Index } : given with { Row = key.Index, LastRow = key.Index };
            if (key.Cells is { } cells)
                line = cells;
            else if (classic)
                line = line with { LastRow = line.Row, LastColumn = line.Column };
            if (key.Field != null)
            {
                state.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "xlrd2", Rich.NamespaceName), new XAttribute("uri", RichSortUri),
                    new XElement(Rich + "richSortCondition", key.Descending ? new XAttribute("descending", "1") : null, new XAttribute("ref", line.ToMarkup()),
                        new XAttribute("richSortKey", key.Field)))));
                continue;
            }
            var condition = new XElement(main + "sortCondition");
            if (key.Descending)
                condition.SetAttributeValue("descending", "1");
            switch (key.On)
            {
                case SortOn.CellColor:
                    condition.SetAttributeValue("sortBy", "cellColor");
                    break;
                case SortOn.FontColor:
                    condition.SetAttributeValue("sortBy", "fontColor");
                    break;
                case SortOn.Icon:
                    condition.SetAttributeValue("sortBy", "icon");
                    newer |= IconSetLook.IsNewer(key.IconSet);
                    break;
            }
            condition.SetAttributeValue("ref", line.ToMarkup());
            if (IconMarkup.Named(key.On == SortOn.Icon ? key.IconSet : null, key.Icon) is { } icon)
            {
                condition.SetAttributeValue("iconSet", icon.Set);
                condition.SetAttributeValue("iconId", icon.Index.ToString(CultureInfo.InvariantCulture));
            }
            if (key.CustomOrder != null)
                condition.SetAttributeValue("customList", string.Join(",", key.CustomOrder));
            if (key.On == SortOn.CellColor)
                condition.SetAttributeValue("dxfId", ColorFormats.SortFill(sheet.Workbook, key.Color));
            else if (key.On == SortOn.FontColor)
                condition.SetAttributeValue("dxfId", ColorFormats.SortFont(sheet.Workbook, key.Color));
            state.Add(condition);
        }
        if (newer)
            IconMarkup.Newer(state);
        return state;
    }
}
