using FreeSlate.Xlsx;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// The parts of tables changed: the tables are read anew when asked for, what fills them from outside goes along, and the
    /// slicers of those that are gone go.
    /// </summary>
    internal void TablesChanged()
    {
        ForgetTables();
        QueryTableParts.Follow();
        Xlsx.Slicers.SlicerEdits.Settle(this);
    }

    /// <summary>The tables are read anew when asked for.</summary>
    void ForgetTables()
    {
        tables = null;
        Calculator.Stale = true;
    }
}
