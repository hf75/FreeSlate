using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>How pivot tables show items as text: in captions of subtotals, in item names and in filters above tables.</summary>
static class PivotText
{
    /// <summary>
    /// The number format of a date's label where the field has none, by what the date holds: a time of day alone, a day
    /// alone or both (measured with the corpus's refreshed tables; the cache's format plays no part).
    /// </summary>
    public static int DateFormat(double serial) => serial < 1 ? 21 : serial == Math.Floor(serial) ? 14 : 22;

    /// <summary>
    /// An item's value as text: a text as it is, a number in a number format (General where none is given), a date in
    /// the field's format or as a date, a time or both, a logical value or an error in the workbook's language, a missing value as
    /// "(blank)".
    /// </summary>
    public static string Label(PivotValue value, Workbook book, int numberFormatId = 0)
    {
        var culture = book.Culture;
        switch (value.Kind)
        {
            case PivotValueKind.Text:
                return value.Text;
            case PivotValueKind.Logical:
                return culture.Logical(value.Logical);
            case PivotValueKind.Error:
                return culture.ErrorText(value.Error);
            case PivotValueKind.Number:
            case PivotValueKind.Date:
                var id = numberFormatId == 0 && value.Kind == PivotValueKind.Date ? DateFormat(value.Number) : numberFormatId;
                var format = id == 0 ? NumberFormat.General : book.Styles.Format(id, culture);
                return format.Format(CellValue.From(value.Number), culture, book.Date1904).Text;
            default:
                return PivotWords.For(culture).Blank;
        }
    }
}
