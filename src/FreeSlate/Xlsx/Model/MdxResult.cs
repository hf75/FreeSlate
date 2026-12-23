using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

/// <summary>A member as a query in MDX gives it.</summary>
public sealed class MdxMember
{
    /// <summary>What names it for good: [Dates].[Year].&amp;[2023].</summary>
    public required string UniqueName { get; init; }

    /// <summary>What is shown for it; empty for blanks.</summary>
    public string Caption { get; init; } = "";

    /// <summary>The unique name of its level: [Dates].[Year].[Year].</summary>
    public string Level { get; init; } = "";

    /// <summary>The number of its level; 0 is that of (All).</summary>
    public int Depth { get; init; }

    /// <summary>The unique name of its hierarchy: [Dates].[Year].</summary>
    public string Hierarchy { get; init; } = "";

    /// <summary>The value of the column it stands for; a blank where it stands for none.</summary>
    public ModelValue Value { get; init; }

    /// <summary>The member above it; null for the first.</summary>
    public MdxMember? Parent { get; init; }

    /// <summary>How many members are below it.</summary>
    public int Children { get; init; }

    /// <summary>What the query asked for with DIMENSION PROPERTIES, in that order.</summary>
    public IReadOnlyList<string> Properties { get; init; } = [];

    public override string ToString() => UniqueName;
}

/// <summary>An axis of a query: its tuples, each with a member of every hierarchy of the axis.</summary>
/// <param name="Properties">The names of the properties the query asked for.</param>
public sealed record MdxAxis(IReadOnlyList<string> Hierarchies, IReadOnlyList<IReadOnlyList<MdxMember>> Tuples, IReadOnlyList<string> Properties);

/// <summary>A cell of a query.</summary>
/// <param name="Value">Its value; a blank where there is none.</param>
/// <param name="Format">The format the measure has.</param>
/// <param name="Error">Why it has no value, where a measure fails.</param>
public readonly record struct MdxCell(ModelValue Value, string Format = "", MdxException? Error = null);

/// <summary>The answer to a query in MDX: the axes, and a cell wherever tuples of them meet.</summary>
public sealed class MdxResult
{
    readonly Culture culture;

    /// <param name="cells">The cells, those of the first axis side by side, for each tuple of the second, and so on; a single one for a query without axes.</param>
    /// <param name="culture">The language numbers and dates are shown in.</param>
    public MdxResult(IReadOnlyList<MdxAxis> axes, IReadOnlyList<MdxCell> cells, Culture? culture = null)
    {
        ArgumentNullException.ThrowIfNull(axes);
        ArgumentNullException.ThrowIfNull(cells);
        if (axes.Aggregate(1L, (count, axis) => count * axis.Tuples.Count) != cells.Count)
            throw new ArgumentException("There has to be a cell for each way tuples of the axes meet.", nameof(cells));
        (Axes, Cells, this.culture) = (axes, cells, culture ?? Culture.EnUS);
    }

    /// <summary>The axes: COLUMNS, ROWS, and those behind them.</summary>
    public IReadOnlyList<MdxAxis> Axes { get; }

    /// <summary>All cells, those of the first axis side by side.</summary>
    public IReadOnlyList<MdxCell> Cells { get; }

    /// <summary>The cell where some tuples meet, one of each axis by its number.</summary>
    public MdxCell this[params ReadOnlySpan<int> at]
    {
        get
        {
            if (at.Length != Axes.Count)
                throw new ArgumentException("One number for each axis is needed.", nameof(at));
            var (place, width) = (0, 1);
            for (var i = 0; i < at.Length; i++)
            {
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)at[i], (uint)Axes[i].Tuples.Count, nameof(at));
                (place, width) = (place + at[i] * width, width * Axes[i].Tuples.Count);
            }
            return Cells[place];
        }
    }

    /// <summary>What a cell shows: its value in the format of the measure.</summary>
    public string Text(params ReadOnlySpan<int> at) => this[at] is { Error: null } cell ? DaxFormat.Show(cell.Value, cell.Format, culture) : "#ERROR";
}
