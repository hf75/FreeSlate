using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>A value formulas get from outside the workbook: a server's, a web page's, a script's. It becomes another one without a cell having changed.</summary>
sealed class OutsideValue(Value value)
{
    /// <summary>What formulas get.</summary>
    public Value Value = value;

    /// <summary>The cells whose formulas asked for it when they were calculated last.</summary>
    public readonly HashSet<(Worksheet Sheet, long Key)> Readers = [];

    /// <summary>Something else than a cell's formula asked, a rule or a formula calculated on its own: nobody says when that needs it no longer.</summary>
    public bool Lasting;

    /// <summary>What is to be done once no formula asks for it any more.</summary>
    public Action? Left;
}

/// <summary>
/// Which cells show which values from outside. A formula is noted by its cell when it asks, not found by its text: what it asks
/// for is only known by calculating it. A value that changed has the cells that asked for it calculated anew.
/// </summary>
sealed class OutsideValues
{
    sealed class Reader(Formula formula)
    {
        public readonly Formula Formula = formula;
        public readonly List<OutsideValue> Values = new(1);
    }

    readonly Dictionary<(Worksheet Sheet, long Key), Reader> readers = [];
    readonly HashSet<OutsideValue> changed = [], left = [];

    // The formulas that asked here: what one of them shows, taken back or done again, is no value of the file's.
    readonly ConditionalWeakTable<Formula, object> calculated = [];

    /// <summary>Whether a value became another one since the cells that show it were marked for calculation.</summary>
    public bool Waits => changed.Count > 0;

    /// <summary>The value a formula asks for, which is noted.</summary>
    public Value Read(Evaluator evaluator, OutsideValue value)
    {
        var place = (evaluator.Sheet, Grid.Key(evaluator.Row, evaluator.Column));
        // The formula of a cell being calculated, or one that stands in none.
        if (!evaluator.Sheet.Cells.TryGet(evaluator.Row, evaluator.Column, out var cell) || (cell.Flags & CellFlags.Busy) == 0 || cell.Formula is not { } formula)
        {
            value.Lasting = true;
            return value.Value;
        }
        if (!evaluator.AsksOutside)
        {
            evaluator.AsksOutside = true;
            Forget(place);
            readers[place] = new Reader(formula);
        }
        if (!ReferenceEquals(value, Kept))
            calculated.TryAdd(formula, this);
        if (readers[place].Values is var values && !values.Contains(value))
        {
            values.Add(value);
            value.Readers.Add(place);
        }
        return value.Value;
    }

    /// <summary>What formulas ask for that keep the value the file gives them, while nobody answers.</summary>
    public readonly OutsideValue Kept = new(Value.BadName) { Lasting = true };

    /// <summary>
    /// Whether a formula is calculated though nobody answers for what it asks: one that has no value of the file's to keep, or none any more.
    /// </summary>
    public bool Alone(Evaluator evaluator) => !evaluator.Sheet.Cells.TryGet(evaluator.Row, evaluator.Column, out var cell) || cell.Kind == ValueKind.Empty || (cell.Flags & CellFlags.Busy) == 0
        || cell.Formula is { } formula && calculated.TryGetValue(formula, out _);

    /// <summary>The formula of a cell asks for nothing now.</summary>
    public void Forget((Worksheet Sheet, long Key) place)
    {
        if (!readers.Remove(place, out var had))
            return;
        foreach (var value in had.Values)
        {
            value.Readers.Remove(place);
            if (value.Readers.Count == 0)
                left.Add(value);
        }
    }

    /// <summary>A value is another one now.</summary>
    public void Renewed(OutsideValue value) => changed.Add(value);

    /// <summary>The cells that show values which became others, once.</summary>
    public List<(Worksheet Sheet, long Key)> Outdated()
    {
        var cells = changed.SelectMany(v => v.Readers).Where(p => p.Sheet.Index >= 0).Distinct().ToList();
        changed.Clear();
        return cells;
    }

    /// <summary>Everything is calculated anew: what changed is seen by that.</summary>
    public void Renew() => changed.Clear();

    /// <summary>After a calculation: cells that hold another formula by now ask for nothing, and values nothing asks for go.</summary>
    public void Settle()
    {
        foreach (var place in readers.Where(r => !Stands(r.Key, r.Value.Formula)).Select(r => r.Key).ToList())
            Forget(place);
        if (left.Count == 0)
            return;
        var gone = left.Where(v => v.Readers.Count == 0 && !v.Lasting).ToList();
        left.Clear();
        foreach (var value in gone)
            value.Left?.Invoke();
    }

    static bool Stands((Worksheet Sheet, long Key) place, Formula formula) =>
        place.Sheet.Index >= 0 && Grid.Cell(place.Key) is var (row, column) && place.Sheet.Cells.TryGet(row, column, out var cell) && ReferenceEquals(cell.Formula, formula);
}
