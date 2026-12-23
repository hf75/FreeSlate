using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

public sealed partial class Workbook
{
    LegacyDrawings? legacy;

    /// <summary>The VML drawings of the sheets, which hold notes, controls and embedded objects.</summary>
    internal LegacyDrawings Legacy => legacy ??= new LegacyDrawings(this);

    /// <summary>Whether the workbook holds macros, whose names the objects that call them are then given in Excel's way.</summary>
    internal bool HasProject => Package.FirstRelationship(part, "vbaProject") is { External: false };
}
