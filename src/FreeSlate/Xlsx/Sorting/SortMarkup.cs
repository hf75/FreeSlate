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
/// (see <see cref="ColorFormats"/>). A range that holds no cells is not sorted and keeps none.
/// </summary>
static class SortMarkup
{
    /// <param name="classic">A sort as Excel's Range.Sort writes it (the one that guesses headers): each condition names the key's first cell (A1).</param>
    public static void Write(Worksheet sheet, RangeRef data, RangeRef given, SortField[] keys, bool matchCase, bool rows, bool classic = false)
    {
        var main = XNamespace.Get(sheet.MainNamespace);
        var state = new XElement(main + "sortState");
        if (!rows)
            state.SetAttributeValue("columnSort", "1");
        if (matchCase)
            state.SetAttributeValue("caseSensitive", "1");
        state.SetAttributeValue("ref", data.ToMarkup());
        foreach (var key in keys)
        {
            var line = rows ? given with { Column = key.Index, LastColumn = key.Index } : given with { Row = key.Index, LastRow = key.Index };
            if (classic)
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
                    break;
            }
            condition.SetAttributeValue("ref", line.ToMarkup());
            if (key.CustomOrder != null)
                condition.SetAttributeValue("customList", string.Join(",", key.CustomOrder));
            if (key.On == SortOn.CellColor)
                condition.SetAttributeValue("dxfId", ColorFormats.SortFill(sheet.Workbook, key.Color));
            else if (key.On == SortOn.FontColor)
                condition.SetAttributeValue("dxfId", ColorFormats.SortFont(sheet.Workbook, key.Color));
            state.Add(condition);
        }
        Put(sheet, state);
    }

    /// <summary>Puts the sort in place of the one the sheet kept.</summary>
    static void Put(Worksheet sheet, XElement state)
    {
        sheet.Sections.RemoveAll(s => s.Name == "sortState");
        RangeEditor.Insert(sheet, "sortState", state.ToString(SaveOptions.DisableFormatting));
    }
}
