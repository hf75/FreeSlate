using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx;

/// <summary>The ways a formula asks another program for a value that goes on changing.</summary>
public enum LiveKind
{
    /// <summary>The function RTD: =RTD("prices.server","","EUR","bid").</summary>
    RealTime,

    /// <summary>A link to a program by Windows' older way (DDE): =Prices|Bank!Euro.</summary>
    Dde,
}

/// <summary>
/// A value formulas want of another program: which program, and what of it. All formulas that ask for the same show one topic's value.
/// </summary>
public sealed class LiveTopic
{
    internal LiveTopic(LiveKind kind, string program, string about, string[] names, Value value) =>
        (Kind, Program, About, Names, Shown) = (kind, program, about, names, new OutsideValue(value));

    internal readonly OutsideValue Shown;

    /// <summary>By which way formulas ask.</summary>
    public LiveKind Kind { get; }

    /// <summary>The program: the name RTD is given first ("prices.server"), or the one before the bar of a DDE link ("Prices").</summary>
    public string Program { get; }

    /// <summary>
    /// For RTD the computer the program runs on, empty for this one; for a DDE link what the program is asked about, the part behind
    /// the bar: a document it has open, or a subject ("Bank").
    /// </summary>
    public string About { get; }

    /// <summary>What is wanted: the texts RTD is given after these two ("EUR", "bid"), or the one item of a DDE link ("Euro").</summary>
    public IReadOnlyList<string> Names { get; }

    /// <summary>The value formulas show, of several the first: that given last, else what the file keeps; #N/A or #BLOCKED! where there is none.</summary>
    public CellValue Value => (Shown.Value.IsArray ? Shown.Value.Array.First : Shown.Value).ToCell();

    /// <summary>The cells whose formulas asked for it when they were calculated last.</summary>
    public IReadOnlyList<(Worksheet Sheet, CellRef Cell)> Cells => [.. Shown.Readers.Where(r => r.Sheet.Index >= 0).Select(r => (r.Sheet, Grid.Cell(r.Key))).OrderBy(r => r.Item1.Index).ThenBy(r => r.Item2.Row).ThenBy(r => r.Item2.Column)];

    public override string ToString() => Kind == LiveKind.Dde ? $"{Program}|{About}!{Names[0]}" : string.Join(", ", (string[])[Program, About, .. Names]);
}
