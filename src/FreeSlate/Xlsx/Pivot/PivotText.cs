using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>How pivot tables show items as text: in captions of subtotals, in item names and in filters above tables.</summary>
static class PivotText
{
    /// <summary>
    /// An item's value as text: a text as it is, a number in a number format (General where none is given), a date in
    /// the field's format or as a short date, a logical value or an error in the workbook's language, a missing value as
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
                var id = numberFormatId == 0 && value.Kind == PivotValueKind.Date ? 14 : numberFormatId;
                var format = id == 0 ? NumberFormat.General : book.Styles.Format(id, culture);
                return format.Format(CellValue.From(value.Number), culture, book.Date1904).Text;
            default:
                return PivotWords.For(culture).Blank;
        }
    }
}
