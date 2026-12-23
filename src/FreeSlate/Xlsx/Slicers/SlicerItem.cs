using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>An item of the filter slicers show: a value of the column or the field, as its button names it. It tells what was when it was asked for.</summary>
public sealed class SlicerItem
{
    internal SlicerItem(SlicerCache cache, int index, string caption, PivotValue value, bool chosen, bool hasData, int row = -1, string? unique = null)
    {
        (Cache, Index, Caption, Value, Chosen, HasData, Row, UniqueName) = (cache, index, caption, value, chosen, hasData, row, unique);
    }

    public SlicerCache Cache { get; }

    /// <summary>The item's place among the items of the pivot cache's field, or among the values of a column in the order they are met.</summary>
    internal int Index { get; }

    /// <summary>The row of the first cell of a table's column that has the value; -1 for others.</summary>
    internal int Row { get; }

    /// <summary>The text on the button: the value as its first cell shows it, "(blank)" for empty cells.</summary>
    public string Caption { get; }

    /// <summary>The value itself; <see cref="PivotValueKind.Missing"/> for empty cells.</summary>
    public PivotValue Value { get; }

    /// <summary>Whether the filter lets the item through. All items of a filter that filters nothing are chosen.</summary>
    public bool Chosen { get; }

    /// <summary>Whether the other filters of the table or the pivot tables leave anything of the item.</summary>
    public bool HasData { get; }

    /// <summary>The name an OLAP source knows the item by; null for others.</summary>
    public string? UniqueName { get; }

    public override string ToString() => Caption;
}
