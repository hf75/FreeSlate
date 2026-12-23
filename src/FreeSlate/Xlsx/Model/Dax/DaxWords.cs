namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>The words that mean something to the language itself.</summary>
enum DaxWord : byte
{
    None,
    Var,
    Return,
    Define,
    Measure,
    Column,
    Table,
    Function,
    Evaluate,
    Order,
    By,
    Asc,
    Desc,
    Start,
    At,
    In,
    Not,
    True,
    False,
    With,
    Visual,
    Shape,
    Axis,
    Rows,
    Columns,
    Group,
    Total,
    Densify,
}

static class DaxWords
{
    static readonly Dictionary<string, DaxWord> words = new(StringComparer.OrdinalIgnoreCase)
    {
        ["VAR"] = DaxWord.Var, ["RETURN"] = DaxWord.Return, ["DEFINE"] = DaxWord.Define, ["MEASURE"] = DaxWord.Measure,
        ["COLUMN"] = DaxWord.Column, ["TABLE"] = DaxWord.Table, ["FUNCTION"] = DaxWord.Function, ["EVALUATE"] = DaxWord.Evaluate,
        ["ORDER"] = DaxWord.Order, ["BY"] = DaxWord.By, ["ASC"] = DaxWord.Asc, ["DESC"] = DaxWord.Desc,
        ["START"] = DaxWord.Start, ["AT"] = DaxWord.At, ["IN"] = DaxWord.In, ["NOT"] = DaxWord.Not,
        ["TRUE"] = DaxWord.True, ["FALSE"] = DaxWord.False, ["WITH"] = DaxWord.With, ["VISUAL"] = DaxWord.Visual,
        ["SHAPE"] = DaxWord.Shape, ["AXIS"] = DaxWord.Axis, ["ROWS"] = DaxWord.Rows, ["COLUMNS"] = DaxWord.Columns,
        ["GROUP"] = DaxWord.Group, ["TOTAL"] = DaxWord.Total, ["DENSIFY"] = DaxWord.Densify,
    };

    public static DaxWord Of(ReadOnlySpan<char> word) => words.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(word, out var known) ? known : DaxWord.None;

    /// <summary>Whether a table of the name has to stand in quotation marks.</summary>
    public static bool IsReserved(string name) => Of(name) is not (DaxWord.None or >= DaxWord.With) || DaxFunctions.Find(name) != null;
}
