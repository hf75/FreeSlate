using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

/// <summary>What a piece of a formula is, for an editor that colours it.</summary>
public enum DaxTokenKind
{
    Comment,

    /// <summary>A word of the language: VAR, RETURN, IN, EVALUATE.</summary>
    Keyword,
    Function,
    Table,

    /// <summary>A name in brackets that is a column, of the model or of a table the formula makes.</summary>
    Column,
    Measure,
    Variable,

    /// <summary>A word that a function takes: DAY, DESC, BOTH.</summary>
    Word,
    Number,
    Text,

    /// <summary>A value that the program gives a query: @name.</summary>
    Parameter,

    /// <summary>An operator, a parenthesis or a comma.</summary>
    Operator,

    /// <summary>What the language has no use for: a character, or a name or text that does not end.</summary>
    Unknown,
}

/// <summary>A piece of a formula.</summary>
/// <param name="Start">Where it starts, counted from 0.</param>
/// <param name="Item">For a name what it means in the model: a <see cref="ModelTable"/>, <see cref="ModelColumn"/> or <see cref="ModelMeasure"/>; null for all else.</param>
public readonly record struct DaxToken(DaxTokenKind Kind, int Start, int Length, object? Item = null);

/// <summary>
/// A formula or query in DAX as an editor needs it: its pieces with what they are, what its names mean, and what is wrong with it. Nothing is
/// calculated for that, and a text that is not finished has its pieces too.
/// </summary>
public sealed class DaxFormula
{
    DaxFormula(string text, IReadOnlyList<DaxToken> tokens, DaxException? error) => (Text, Tokens, Error) = (text, tokens, error);

    public string Text { get; }

    /// <summary>The pieces in their order; between them are only spaces and ends of lines.</summary>
    public IReadOnlyList<DaxToken> Tokens { get; }

    /// <summary>The first thing that is wrong, with its place; null for a formula that can be calculated, though not every value need have a result.</summary>
    public DaxException? Error { get; }

    /// <summary>Reads a formula, or a query that begins with DEFINE or EVALUATE.</summary>
    /// <param name="model">The model its names are looked up in; without one only its text is read.</param>
    /// <param name="table">The table it belongs to: that of the measure or of the column.</param>
    /// <param name="isColumn">Whether it calculates a column of the table, and so has a row of it at hand.</param>
    public static DaxFormula Parse(string text, DataModel? model = null, ModelTable? table = null, bool isColumn = false)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (isColumn)
            ArgumentNullException.ThrowIfNull(table);
        Syntax? syntax = null;
        DaxException? error = null;
        try
        {
            syntax = FormulaNames.IsQuery(text) ? DaxParser.Query(text) : DaxParser.Formula(text);
        }
        catch (DaxException e)
        {
            error = e;
        }
        var names = model == null ? null : new FormulaNames(model);
        IReadOnlyList<FormulaNames.Use> uses = syntax == null || names == null ? [] : names.In(syntax, table, isColumn ? FormulaKind.Column : FormulaKind.Any, out error);
        return new DaxFormula(text, FormulaNames.Tokens(text, model, uses), error);
    }
}
