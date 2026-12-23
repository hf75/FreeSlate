using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;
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

    /// <summary>
    /// What a cell of a sheet holds; null for one that holds nothing, or only what a spilling formula or a data table fills it with.
    /// Every cell of an array formula has the formula, moved along with it: that is how Excel logs one, as though each were typed
    /// by itself (measured: {=A1:A3*3} in F1:F3 is =A1:A3*3, =A2:A4*3 and =A3:A5*3).
    /// </summary>
    public static LoggedCell? Of(Worksheet sheet, int row, int column)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell))
            return null;
        var place = new CellRef(row, column);
        if (cell.HasFormula)
            return new LoggedCell(place, CellValue.Empty, null, sheet.Formula(row, column)![1..]);
        if ((cell.Flags & CellFlags.ArrayPart) != 0 && sheet.Arrays.Values.FirstOrDefault(a => !a.Dynamic && a.Range.Contains(place)) is { } array)
        {
            return sheet.Cells.Find(array.Range.Row, array.Range.Column).Formula is { } formula && FormulaText.Parts(formula) is { } parts
                ? new LoggedCell(place, CellValue.Empty, null, FormulaWriter.Write(parts, row, column)) : null;
        }
        return cell.Kind == ValueKind.Empty || (cell.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) != 0 ? null : new LoggedCell(place, cell.Value, cell.TextItem as RichText, null);
    }

    /// <summary>What the cells of a range hold, those that hold nothing left out.</summary>
    public static List<LoggedCell> Of(Worksheet sheet, RangeRef range)
    {
        var held = new List<LoggedCell>();
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                if (Of(sheet, r, row.Cells[i].Column) is { } cell)
                    held.Add(cell);
            }
        }
        return held;
    }

    /// <summary>Whether two cells hold the same, wherever they are.</summary>
    public static bool Same(LoggedCell? a, LoggedCell? b)
    {
        if (a is null or { IsEmpty: true } || b is null or { IsEmpty: true })
            return a is null or { IsEmpty: true } && b is null or { IsEmpty: true };
        return a.Value == b.Value && a.Formula == b.Formula && a.Rich?.Markup == b.Rich?.Markup && a.Fills?.Rows == b.Fills?.Rows && a.Fills?.Columns == b.Fills?.Columns;
    }

    /// <summary>The element that says so in a log, as Excel writes it: a text in the cell itself, a formula without its result.</summary>
    public XElement Element(XName name)
    {
        var main = name.Namespace;
        var element = new XElement(name, new XAttribute("r", Cell.ToString()));
        if (Formula != null)
        {
            element.Add(new XElement(main + "f", Fills is { IsSingleCell: false } range ? new object[] { new XAttribute("t", "array"), new XAttribute("ref", range.ToString()) } : null, XString.Encode(Formula)));
            return element;
        }
        switch (Value.Kind)
        {
            case ValueKind.Number:
                element.Add(new XElement(main + "v", Value.Number.ToString("R", CultureInfo.InvariantCulture)));
                break;
            case ValueKind.Logical:
                element.Add(new XAttribute("t", "b"), new XElement(main + "v", Value.Logical ? "1" : "0"));
                break;
            case ValueKind.Error:
                element.Add(new XAttribute("t", "e"), new XElement(main + "v", Value.Error.Text()));
                break;
            case ValueKind.Text:
                element.Add(new XAttribute("t", "inlineStr"), Inline(main));
                break;
        }
        return element;
    }

    XElement Inline(XNamespace main)
    {
        if (Rich != null)
        {
            // The runs as the workbook keeps them, in the namespace of its own elements.
            try { return XElement.Parse($"<is xmlns=\"{main.NamespaceName}\">{Rich.Markup}</is>", LoadOptions.PreserveWhitespace); }
            catch (XmlException) { }
        }
        var text = Value.Text;
        var spaced = text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]));
        return new XElement(main + "is", new XElement(main + "t", spaced ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, XString.Encode(text)));
    }

    /// <summary>Gives a cell of a sheet what this one holds.</summary>
    public void Put(Worksheet sheet, CellRef at)
    {
        if (at.Row >= Grid.Rows || at.Column >= Grid.Columns)
            return;
        if (Formula != null)
        {
            // What is no formula would make the workbook one Excel does not open.
            if (FormulaParser.TryParse(Formula, at.Row, at.Column) == null)
                sheet.ClearCells(new RangeRef(at), CellClear.Contents);
            else if (Fills is { IsSingleCell: false } range && at.Row + range.Rows <= Grid.Rows && at.Column + range.Columns <= Grid.Columns)
                sheet.SetArrayFormula(new RangeRef(at.Row, at.Column, at.Row + range.Rows - 1, at.Column + range.Columns - 1), Formula);
            else
                sheet.SetFormula(at.Row, at.Column, Formula);
            return;
        }
        sheet.SetValue(at.Row, at.Column, Value);
        if (Rich != null)
            sheet.Cells.Edit(at.Row, at.Column).SetText(Rich);
    }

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
                    object read;
                    // Elements where there can only be text.
                    try { read = RichText.Read(reader); }
                    catch (XmlException) { read = inline.Value; }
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
