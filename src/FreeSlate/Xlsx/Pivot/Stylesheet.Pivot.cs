using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// What pivot tables add to a workbook's formats: the drop-down button of their captions and filters.
public sealed partial class Stylesheet
{
    /// <summary>
    /// The place of the cell format that is another one with or without the button of a pivot table's field (pivotButton);
    /// added where the workbook has none such.
    /// </summary>
    internal int EnsurePivotButton(int index, bool button)
    {
        if (cellFormats.Count == 0)
        {
            cellFormats.Add(Fallback);
            cellFormatMarkup.Add(null);
        }
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        if (from.PivotButton == button)
            return index;
        for (var i = 0; i < cellFormats.Count; i++)
        {
            var other = cellFormats[i];
            if (other.PivotButton == button && other.NumberFormatId == from.NumberFormatId && other.FontId == from.FontId && other.FillId == from.FillId
                && other.BorderId == from.BorderId && other.NamedFormatIndex == from.NamedFormatIndex && other.QuotePrefix == from.QuotePrefix
                && Same(other.Alignment, from.Alignment) && Same(other.Protection, from.Protection)
                && other.ApplyNumberFormat == from.ApplyNumberFormat && other.ApplyFont == from.ApplyFont && other.ApplyFill == from.ApplyFill
                && other.ApplyBorder == from.ApplyBorder && other.ApplyAlignment == from.ApplyAlignment && other.ApplyProtection == from.ApplyProtection)
                return i;
        }
        var markup = cellFormatMarkup[index] is { } old ? new XElement(old) : new XElement(XName.Get("xf", ""),
            new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("xfId", 0));
        markup.SetAttributeValue("pivotButton", button ? "1" : null);
        cellFormats.Add(new CellFormat(this)
        {
            NumberFormatId = from.NumberFormatId,
            FontId = from.FontId, FillId = from.FillId, BorderId = from.BorderId,
            Font = from.Font, Fill = from.Fill, Border = from.Border, Alignment = from.Alignment, Protection = from.Protection,
            NamedFormatIndex = from.NamedFormatIndex, QuotePrefix = from.QuotePrefix, PivotButton = button,
            ApplyNumberFormat = from.ApplyNumberFormat, ApplyFont = from.ApplyFont, ApplyFill = from.ApplyFill, ApplyBorder = from.ApplyBorder,
            ApplyAlignment = from.ApplyAlignment, ApplyProtection = from.ApplyProtection,
        });
        cellFormatMarkup.Add(markup);
        addedCellFormats.Add(markup);
        return cellFormats.Count - 1;
    }
}
