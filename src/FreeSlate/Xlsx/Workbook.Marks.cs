namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>Counts what was changed: what lies on a sheet and follows its formulas is looked at again when it is another than before.</summary>
    internal int Changes => changes;
}
