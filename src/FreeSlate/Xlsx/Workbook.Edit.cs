using FreeSlate.Xlsx;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The parts of tables changed: the tables are read anew when asked for, and what fills them from outside goes along.</summary>
    /// <param name="restored">Whether a state of before was given back, all parts together.</param>
    internal void TablesChanged(bool restored = false)
    {
        tables = null;
        Calculator.Stale = true;
        if (!restored)
            QueryTableParts.Follow();
    }
}
