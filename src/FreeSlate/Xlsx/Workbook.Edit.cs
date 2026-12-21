using FreeSlate.Xlsx;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The parts of tables changed: the tables are read anew when asked for.</summary>
    internal void TablesChanged()
    {
        tables = null;
        Calculator.Stale = true;
    }
}
