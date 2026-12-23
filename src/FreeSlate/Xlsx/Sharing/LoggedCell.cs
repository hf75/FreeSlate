using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// What a log keeps of a cell (18.11.1.3, 18.11.1.5): its place and its value or its formula, without the formula's result
/// (measured: &lt;nc r="C6"&gt;&lt;f&gt;1/0&lt;/f&gt;&lt;/nc&gt;, a text in the cell itself, &lt;nc r="A3"/&gt; for a cell emptied).
/// </summary>
sealed record LoggedCell(CellRef Cell, CellValue Value, RichText? Rich, string? Formula)
{
    /// <summary>The range an array formula or a data table fills from this cell; for an array formula, whether it is one that grows by itself.</summary>
    public RangeRef? Fills { get; init; }

    public bool IsEmpty => Formula == null && Value.Kind == ValueKind.Empty;

    /// <summary>What an element of a log says; null where it names no cell.</summary>
    public static LoggedCell? Read(XElement? element, Workbook book)
    {
        if (element == null || !CellRef.TryParse((string?)element.Attribute("r"), out var cell))
            return null;
        var main = element.Name.Namespace;
        var formula = element.Element(main + "f");
        RangeRef? fills = (string?)formula?.Attribute("t") is "array" && RangeRef.TryParse((string?)formula.Attribute("ref"), out var range) ? range : null;
        var text = element.Element(main + "v")?.Value;
        RichText? rich = null;
        var value = CellValue.Empty;
        switch ((string?)element.Attribute("t"))
        {
            case "inlineStr" when element.Element(main + "is") is { } inline:
                using (var reader = inline.CreateReader())
                {
                    reader.MoveToContent();
                    var read = RichText.Read(reader);
                    rich = read as RichText;
                    value = CellValue.From(read.ToString() ?? "");
                }
                break;
            case "inlineStr" or "str" when text != null:
                value = CellValue.From(XString.Decode(text));
                break;
            case "s" when int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < book.Strings.Count:
                rich = book.Strings[index] as RichText;
                value = CellValue.From(book.Strings[index].ToString() ?? "");
                break;
            case "b" when text is { Length: > 0 }:
                value = CellValue.From(text is "1" or "true");
                break;
            case "e" when text is { Length: > 0 }:
                value = CellValue.From(CellErrors.TryParse(text, out var error) ? error : CellError.Value);
                break;
            case "d" when text is { Length: > 0 }:
                value = DateSerial.TryParse(text, book.Date1904, out var serial) ? CellValue.From(serial) : CellValue.From(text);
                break;
            case null or "n" when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number):
                value = CellValue.From(number);
                break;
        }
        return new LoggedCell(cell, value, rich, formula?.Value is { Length: > 0 } written ? XString.Decode(written) : null) { Fills = fills };
    }
}
