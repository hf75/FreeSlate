using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// Rich values in cells: entities with fields, pictures, links.
public sealed partial class Worksheet
{
    /// <summary>
    /// The rich value of a cell: an entity with its fields, a picture in the cell, a link, a number with its own format;
    /// null for a plain value and an empty cell. <see cref="this[int, int]"/> gives the value that stands for it, with the
    /// rich one in it; setting a cell to a <see cref="Xlsx.RichValue"/> puts one in.
    /// </summary>
    public RichValue? RichValue(int row, int column) => this[row, column].Rich;

    /// <inheritdoc cref="RichValue(int, int)"/>
    public RichValue? RichValue(string cell) => this[cell].Rich;

    /// <summary>
    /// Makes the entities of a range the texts they show (Excel's DataTypeToText, "Convert to Text"): their fields are gone, the
    /// other cells stay as they are.
    /// </summary>
    /// <exception cref="InvalidOperationException">The range holds no entity, or the sheet is protected and one of them locked.</exception>
    public void DataTypeToText(RangeRef range)
    {
        Load();
        var found = new List<(int Row, int Column, string Text)>();
        foreach (var (r, c) in Present([Checked(range)]))
        {
            if (this[r, c].Rich is { Kind: RichKind.Entity or RichKind.LinkedEntity } rich && !HasFormula(r, c))
                found.Add((r, c, RichShown.Text(rich, Workbook.Culture, Workbook.Date1904)));
        }
        if (found.Count == 0)
            throw new InvalidOperationException("The range holds no entity to make a text of.");
        if (Refusals.Protection(this) != null && found.Exists(f => Style(f.Row, f.Column).Protection.Locked))
            throw new InvalidOperationException(Refusals.Protected);
        foreach (var (r, c, text) in found)
            SetValue(r, c, CellValue.From(text));
    }

    /// <inheritdoc cref="DataTypeToText(RangeRef)"/>
    public void DataTypeToText(string range) => DataTypeToText(RangeRef.Parse(range));

    /// <summary>
    /// The name commands call a cell by (measured with the labels of subtotals and the categories of charts): an entity and a link
    /// have their text, a picture its alternative text, a check box is its logical value, and a number has the format of its cell,
    /// whatever its own is (12.5 with the format 0.000 is 12.5).
    /// </summary>
    internal string Called(int row, int column)
    {
        var value = this[row, column];
        var culture = Workbook.Culture;
        return value.IsEmpty ? "" : value.Rich is { Basic.Kind: ValueKind.Error } rich ? RichShown.Text(rich, culture, Workbook.Date1904)
            : Style(row, column).NumberFormat(culture).Format(value.Plain, culture, Workbook.Date1904).Text;
    }

    /// <summary>Whether a cell shows something that is no text: a picture or a check box.</summary>
    internal bool ShowsNoText(int row, int column) =>
        this[row, column] is var value && (value.Rich?.Picture != null || value.Kind == ValueKind.Logical && Style(row, column).Control == CellControl.CheckBox);
}
