using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Calc;

// The values of cubes. A report has thousands of cells with CUBEVALUE, and each value takes a run over the rows of a table, while a thousand of
// them asked for together take little more than one. So the formulas that need a value not known yet wait, with those that read them, until the rest
// is calculated; then all the values are asked for at once.
sealed partial class Calculator
{
    CubeLink? cubes;

    /// <summary>The cubes formulas ask.</summary>
    public CubeLink Cubes => cubes ??= new CubeLink(this);

    /// <summary>Whether a formula that needs a value of a cube waits for the others; if not, it asks for its own.</summary>
    internal bool Gathers { get; private set; }

    /// <summary>The formula being calculated needs a value that was not asked for yet, or reads a cell that waits for one.</summary>
    internal bool Awaits;

    /// <summary>The formulas that wait for values of cubes.</summary>
    HashSet<(Worksheet Sheet, long Key)>? awaiting;

    /// <summary>How often formulas may wait: a value can say which member another one is asked for. After that each formula asks for itself.</summary>
    const int MostRounds = 32;

    /// <summary>Whether what cubes say changed since formulas asked them: they are to be calculated again.</summary>
    bool Cubed => cubes is { Outdated: true };

    /// <summary>A formula that is marked waits for a value of a cube: what reads it waits, too.</summary>
    bool Waits(Worksheet sheet, int row, int column)
    {
        var key = (sheet, Grid.Key(row, column));
        if (Gathers && awaiting!.Contains(key))
            return Awaits = true;
        awaiting!.Remove(key);
        return false;
    }

    /// <summary>Calculates the formulas that waited, once the values they need are asked for.</summary>
    void Awaited()
    {
        for (var round = 1; awaiting is { } waited; round++)
        {
            awaiting = null;
            cubes!.Ask();
            Gathers = round < MostRounds;
            foreach (var (sheet, key) in waited)
                Settle(sheet, (int)(key >> 14), (int)(key & (Grid.Columns - 1)));
        }
        Gathers = false;
    }
}
