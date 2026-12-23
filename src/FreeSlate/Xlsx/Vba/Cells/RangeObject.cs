using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a range counts and For Each goes over: its cells, its rows (Range.Rows) or its columns.</summary>
enum RangeKind : byte
{
    Cells, Rows, Columns,
}

/// <summary>
/// Cells of a sheet, in one rectangle or several (areas): what macros work with most. Two ranges of the same cells are two objects to a macro, as in Excel
/// (Range("A1") Is Range("A1") is False).
/// </summary>
sealed partial class RangeObject : SheetPart
{
    public static readonly VbaType Described = VbaType.Of<RangeObject>("Range", Describe);

    public RangeObject(Worksheet sheet, RangeRef area, RangeKind kind = RangeKind.Cells) : base(sheet) => (Area, areas, Kind) = (area, null, kind);

    public RangeObject(Worksheet sheet, IReadOnlyList<RangeRef> areas, RangeKind kind = RangeKind.Cells) : base(sheet) =>
        (Area, this.areas, Kind) = (areas[0], areas.Count > 1 ? areas : null, kind);

    readonly IReadOnlyList<RangeRef>? areas;

    /// <summary>The first rectangle: what most members work on.</summary>
    public RangeRef Area { get; }

    /// <summary>All rectangles, at least one.</summary>
    public IReadOnlyList<RangeRef> Areas => areas ?? [Area];

    public RangeKind Kind { get; }

    public override VbaType Type => Described;
}
