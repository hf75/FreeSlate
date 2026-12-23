using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>An item of the filter slicers show: a value of the column or the field, as its button names it. It tells what was when it was asked for.</summary>
public sealed class SlicerItem
{
    internal SlicerItem(SlicerCache cache, int index, string caption, PivotValue value, bool chosen, bool hasData, int row = -1, string? unique = null, int level = 0, bool lost = false)
    {
        (Cache, Index, Caption, Value, HasData, Row, UniqueName, Level, IsLost) = (cache, index, caption, value, hasData, row, unique, level, lost);
        this.chosen = chosen;
    }

    bool chosen;

    public SlicerCache Cache { get; }

    /// <summary>The item's place among the items of the pivot cache's field, or among the values of a column in the order they are met.</summary>
    internal int Index { get; }

    /// <summary>The row of the first cell of a table's column that has the value; -1 for others.</summary>
    internal int Row { get; }

    /// <summary>The text on the button: the value as its first cell shows it, "(blank)" for empty cells.</summary>
    public string Caption { get; }

    /// <summary>The value itself; <see cref="PivotValueKind.Missing"/> for empty cells.</summary>
    public PivotValue Value { get; }

    /// <summary>
    /// Whether the filter lets the item through. All items of a filter that filters nothing are chosen; where the last one
    /// chosen is taken away, all are chosen again, as in Excel. Several items are chosen faster at once
    /// (<see cref="SlicerCache.Choose(IEnumerable{SlicerItem})"/>).
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet of the table or a pivot table is protected, or the item is one of an OLAP source.</exception>
    public bool Chosen
    {
        get => chosen;
        set
        {
            Cache.Set(this, value);
            chosen = Cache.Now(this)?.chosen ?? value;
        }
    }

    /// <summary>Whether the other filters of the table or the pivot tables leave anything of the item.</summary>
    public bool HasData { get; }

    /// <summary>Whether the source of the pivot tables no longer has the item, which their cache still knows.</summary>
    public bool IsLost { get; }

    /// <summary>The level of an OLAP hierarchy the item is of; 0 for others.</summary>
    internal int Level { get; }

    /// <summary>The name an OLAP source knows the item by; null for others.</summary>
    public string? UniqueName { get; }

    public override string ToString() => Caption;
}
