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
/// not sorted and keeps none.
/// </summary>
static class SortMarkup
{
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
