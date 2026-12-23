namespace FreeSlate.Xlsx;

public sealed partial class SheetDrawing
{
    internal SheetDrawing? Parent => null;
    internal IReadOnlyList<SheetDrawing> Members => [];
    internal IEnumerable<SheetDrawing> AllMembers => [];
    internal IReadOnlyList<SheetDrawing> Ungroup() => throw new InvalidOperationException("later");
    internal SheetDrawing CopyTo(Worksheet sheet, double left, double top) => throw new InvalidOperationException("later");
}
public sealed partial class Worksheet
{
    internal SheetDrawing Group(params SheetDrawing[] objects) => throw new InvalidOperationException("later");
}
