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
}
