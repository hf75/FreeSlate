using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

public sealed partial class Workbook
{
    LegacyDrawings? legacy;

    /// <summary>The VML drawings of the sheets, which hold notes, controls and embedded objects.</summary>
    internal LegacyDrawings Legacy => legacy ??= new LegacyDrawings(this);
}
