using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Rich;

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
        if (UsedRange?.Intersect(range) is { } area)
        {
            for (var r = area.Row; r <= area.LastRow; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    if (this[r, c].Rich is { Kind: RichKind.Entity or RichKind.LinkedEntity } rich && !HasFormula(r, c))
                        found.Add((r, c, RichShown.Text(rich, Workbook.Culture, Workbook.Date1904)));
                }
            }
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
}
