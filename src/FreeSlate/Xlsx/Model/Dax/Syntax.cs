namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A part of a formula as it is written. Places count characters of the text it was read from.</summary>
abstract class Syntax(int start, int end)
{
    public readonly int Start = start;
    public readonly int End = end;

    public int Length => End - Start;

    /// <summary>The parts it is made of.</summary>
    protected virtual IEnumerable<Syntax?> Parts => [];

    /// <summary>It and all that is in it, each before its parts, in the order of the text.</summary>
    public IEnumerable<Syntax> All()
    {
        var open = new Stack<Syntax>([this]);
        while (open.TryPop(out var part))
        {
            yield return part;
            foreach (var inner in part.Parts.Reverse())
            {
                if (inner != null)
                    open.Push(inner);
            }
        }
    }
}

/// <summary>A number, a text, a date or a logical value.</summary>
sealed class ConstantSyntax(int start, int end, ModelValue value) : Syntax(start, end)
{
    public readonly ModelValue Value = value;
}

/// <summary>
/// A name: of a table (Sales, 'Net sales'), a variable, a column (Sales[Amount]) or something in brackets alone, a column of the row at hand or
/// a measure ([Amount]).
/// </summary>
sealed class NameSyntax(int start, int end, string? table, string? column, bool quoted) : Syntax(start, end)
{
    /// <summary>What stands before the brackets, or the only name; null where the brackets stand alone.</summary>
    public readonly string? Table = table;

    public readonly string? Column = column;

    /// <summary>Whether the table's name stands in quotation marks: then it is no variable.</summary>
    public readonly bool Quoted = quoted;

    public override string ToString() => (Table == null ? "" : DaxLexer.Table(Table)) + (Column == null ? "" : DaxLexer.Bracket(Column));
}

/// <summary>A function with its arguments; one left out is null.</summary>
sealed class CallSyntax(int start, int end, string name, int nameLength, Syntax?[] arguments) : Syntax(start, end)
{
    public readonly string Name = name;
    public readonly int NameLength = nameLength;
    public readonly Syntax?[] Arguments = arguments;

    protected override IEnumerable<Syntax?> Parts => Arguments;
}

enum Operator : byte
{
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Join,
    Equal,
    StrictEqual,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
    In,
    And,
    Or,
    Minus,
    Plus,
    Not,
}

/// <summary>An operator before its operand: a sign or NOT.</summary>
sealed class UnarySyntax(int start, int end, Operator op, Syntax operand) : Syntax(start, end)
{
    public readonly Operator Op = op;
    public readonly Syntax Operand = operand;

    protected override IEnumerable<Syntax?> Parts => [Operand];
}

/// <summary>
/// Operators of one rank in a row, which work from left to right: first and second, the result and the third. A chain of hundreds, as programs
/// write them, is one part and not hundreds in one another.
/// </summary>
sealed class ChainSyntax(int start, int end, Syntax first, (Operator Op, int At, Syntax Operand)[] rest) : Syntax(start, end)
{
    public readonly Syntax First = first;
    public readonly (Operator Op, int At, Syntax Operand)[] Rest = rest;

    protected override IEnumerable<Syntax?> Parts => Rest.Select(r => r.Operand).Prepend(First);
}

/// <summary>Several values in parentheses, as they stand before IN and in the rows of a table: (1, "a").</summary>
sealed class TupleSyntax(int start, int end, Syntax[] items) : Syntax(start, end)
{
    public readonly Syntax[] Items = items;

    protected override IEnumerable<Syntax?> Parts => Items;
}

/// <summary>A table written out: { 1, 2 } or { (1, "a"), (2, "b") }.</summary>
sealed class RowsSyntax(int start, int end, Syntax[] rows) : Syntax(start, end)
{
    public readonly Syntax[] Rows = rows;

    protected override IEnumerable<Syntax?> Parts => Rows;
}

/// <summary>A variable: VAR name = value.</summary>
sealed class VariableSyntax(int start, int end, string name, int nameStart, Syntax value) : Syntax(start, end)
{
    public readonly string Name = name;
    public readonly int NameStart = nameStart;
    public readonly Syntax Value = value;

    protected override IEnumerable<Syntax?> Parts => [Value];
}

/// <summary>Variables and what is made of them: VAR … RETURN ….</summary>
sealed class LetSyntax(int start, int end, VariableSyntax[] variables, Syntax body) : Syntax(start, end)
{
    public readonly VariableSyntax[] Variables = variables;
    public readonly Syntax Body = body;

    protected override IEnumerable<Syntax?> Parts => [.. Variables, Body];
}

/// <summary>A parameter the program that runs the query gives a value: @name.</summary>
sealed class ParameterSyntax(int start, int end, string name) : Syntax(start, end)
{
    public readonly string Name = name;
}

/// <summary>What a query defines before its first EVALUATE.</summary>
abstract class DefinitionSyntax(int start, int end) : Syntax(start, end);

/// <summary>MEASURE Table[Name] = …, COLUMN Table[Name] = … or TABLE Name = ….</summary>
sealed class ObjectSyntax(int start, int end, DaxWord kind, NameSyntax name, Syntax value) : DefinitionSyntax(start, end)
{
    public readonly DaxWord Kind = kind;
    public readonly NameSyntax Name = name;
    public readonly Syntax Value = value;

    /// <summary>For a table the shape of the visual its visual calculations work on: WITH VISUAL SHAPE ….</summary>
    public ShapeSyntax? Shape { get; init; }

    protected override IEnumerable<Syntax?> Parts => [Name, Value, Shape];
}

/// <summary>VAR name = … among the definitions of a query.</summary>
sealed class SharedVariableSyntax(int start, int end, VariableSyntax variable) : DefinitionSyntax(start, end)
{
    public readonly VariableSyntax Variable = variable;

    protected override IEnumerable<Syntax?> Parts => [Variable];
}

/// <summary>FUNCTION name = (a : INT64, b) => ….</summary>
sealed class FunctionSyntax(int start, int end, string name, ParameterDefinition[] parameters, Syntax body) : DefinitionSyntax(start, end)
{
    public readonly string Name = name;
    public readonly ParameterDefinition[] Parameters = parameters;
    public readonly Syntax Body = body;

    protected override IEnumerable<Syntax?> Parts => [.. Parameters.Select(p => p.Default), Body];
}

/// <summary>A parameter of a function written in DAX: its name, the words after its colon, and what it is where the call leaves it out.</summary>
sealed record ParameterDefinition(string Name, string[] Hints, Syntax? Default);

/// <summary>The axes of a visual: which columns of the table stand on them, in groups from the outermost to the innermost.</summary>
sealed class ShapeSyntax(int start, int end, List<AxisSyntax> axes, string? densify) : Syntax(start, end)
{
    public readonly List<AxisSyntax> Axes = axes;
    public readonly string? Densify = densify;

    protected override IEnumerable<Syntax?> Parts => Axes.SelectMany(a => a.Groups.SelectMany(g => g.Columns.Append(g.Total)).Concat<Syntax?>(a.Order.Select(o => o.Key)));
}

/// <param name="Name">ROWS, COLUMNS or, for one visual beside the other, ROWPAGES.</param>
sealed record AxisSyntax(string Name, List<AxisGroup> Groups, OrderSyntax[] Order);

/// <summary>Columns of an axis that stand together, and the column that says of a row that it is their total.</summary>
sealed record AxisGroup(List<NameSyntax> Columns, NameSyntax? Total);

/// <summary>A key a table is sorted by.</summary>
sealed record OrderSyntax(Syntax Key, bool Descending);

/// <summary>EVALUATE table ORDER BY … START AT ….</summary>
sealed class EvaluateSyntax(int start, int end, Syntax table, OrderSyntax[] order, Syntax[] startAt) : Syntax(start, end)
{
    public readonly Syntax Table = table;
    public readonly OrderSyntax[] Order = order;
    public readonly Syntax[] StartAt = startAt;

    protected override IEnumerable<Syntax?> Parts => [Table, .. Order.Select(o => o.Key), .. StartAt];
}

/// <summary>A query: DEFINE … EVALUATE ….</summary>
sealed class QuerySyntax(int start, int end, DefinitionSyntax[] definitions, EvaluateSyntax[] evaluations) : Syntax(start, end)
{
    public readonly DefinitionSyntax[] Definitions = definitions;
    public readonly EvaluateSyntax[] Evaluations = evaluations;

    protected override IEnumerable<Syntax?> Parts => [.. Definitions, .. Evaluations];
}
