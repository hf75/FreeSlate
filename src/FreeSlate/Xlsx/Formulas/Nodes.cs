namespace FreeSlate.Xlsx.Formulas;

enum BinaryOp : byte
{
    Equal, NotEqual, Less, LessEqual, Greater, GreaterEqual,
    Concat,
    Add, Subtract,
    Multiply, Divide,
    Power,
    /// <summary>The comma between references: all cells of both.</summary>
    Union,
    /// <summary>The blank between references: the cells both have.</summary>
    Intersect,
    /// <summary>The colon between references: the rectangle around both.</summary>
    Range,
}

/// <summary>
/// A part of a formula as it was read: a value, a reference, an operator with what it works on, a function with its
/// arguments. Every part keeps the blanks and line breaks written before it, so a formula reads again as it was typed.
/// </summary>
abstract class Node
{
    /// <summary>The whitespace before the part's first character.</summary>
    public string Space = "";
}

sealed class NumberNode(double value, string text) : Node
{
    public readonly double Value = value;

    /// <summary>The number as it was written.</summary>
    public readonly string Text = text;
}

sealed class TextNode(string value) : Node
{
    public readonly string Value = value;
}

sealed class LogicalNode(bool value, string text) : Node
{
    public readonly bool Value = value;
    public readonly string Text = text;
}

/// <summary>An error value written into the formula; #REF! also stands where a reference was lost, then with what followed it (a cell of a deleted sheet reads #REF!A1).</summary>
sealed class ErrorNode(CellError value, string text) : Node
{
    public readonly CellError Value = value;
    public readonly string Text = text;
}

/// <summary>An array of constants, {1,2;3,4}: its values row by row.</summary>
sealed class ArrayNode(int rows, int columns, CellValue[] items, string[] texts) : Node
{
    public readonly int Rows = rows, Columns = columns;
    public readonly CellValue[] Items = items;

    /// <summary>The items as they were written.</summary>
    public readonly string[] Texts = texts;

    /// <summary>The array as the calculation works with it (set when it is first asked for).</summary>
    internal object? Bound;
}

/// <summary>A sign before a value, or the at sign of implicit intersection.</summary>
sealed class UnaryNode(char op, Node operand) : Node
{
    public readonly char Op = op;
    public readonly Node Operand = operand;
}

/// <summary>What follows a value: the percent sign, or the hash that names all cells an array formula spilled into.</summary>
sealed class PostfixNode(Node operand, char op, string opSpace) : Node
{
    public readonly Node Operand = operand;
    public readonly char Op = op;
    public readonly string OpSpace = opSpace;
}

sealed class BinaryNode(BinaryOp op, Node left, Node right, string opSpace) : Node
{
    public readonly BinaryOp Op = op;
    public readonly Node Left = left, Right = right;

    /// <summary>The whitespace before the operator; for the intersection it is the operator.</summary>
    public readonly string OpSpace = opSpace;

    /// <summary>Whether the operator joins references (the colon, the comma, the blank); every other one works out a value.</summary>
    public bool Joins => Op is BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect;
}

sealed class ParenNode(Node inner, string closeSpace) : Node
{
    public readonly Node Inner = inner;
    public readonly string CloseSpace = closeSpace;

    /// <summary>Whether the reader has put them there, around a name behind a colon (=Total:A), and nobody typed them.</summary>
    public bool Added { get; init; }
}

/// <summary>An argument left out: the place between two commas.</summary>
sealed class MissingNode : Node;

/// <summary>A function with its arguments; the name as it was written, with the prefixes files give newer functions (_xlfn.).</summary>
sealed class FunctionNode(string name, Node[] arguments, string closeSpace) : Node
{
    public readonly string Name = name;
    public readonly Node[] Arguments = arguments;
    public readonly string CloseSpace = closeSpace;

    /// <summary>The whitespace between each argument and the comma after it, null where there is none.</summary>
    public string[]? Gaps;

    /// <summary>
    /// The word a field of a cell was typed as, "A1.Population": it is a name where only a reference may stand, and where
    /// such a name is defined. Null for a function, and for a field written otherwise.
    /// </summary>
    public string? Word;

    /// <summary>Whether the name was typed between apostrophes (see <see cref="NameNode.Quoted"/>).</summary>
    public bool Quoted { get; init; }

    /// <summary>What the calculation found the name to be (set when the formula is first calculated).</summary>
    internal object? Bound;
}

/// <summary>A value called with arguments: what a LAMBDA written in place is.</summary>
sealed class CallNode(Node target, Node[] arguments, string closeSpace) : Node
{
    public readonly Node Target = target;
    public readonly Node[] Arguments = arguments;
    public readonly string CloseSpace = closeSpace;
    public string[]? Gaps;
}

/// <summary>What is shown in place of a part and is none itself: the value it came to, where a formula is looked at step by step.</summary>
sealed class ShownNode(string text) : Node
{
    public readonly string Text = text;
}

/// <summary>
/// What stands before the exclamation mark of a reference: a sheet, a range of sheets (Sheet1:Sheet3), and before them
/// a workbook, which files name by its number among the external links ([1]).
/// </summary>
sealed class SheetPrefix(string text, string? book, string? first, string? last)
{
    /// <summary>The prefix as it was written, with its quotes, without the exclamation mark.</summary>
    public readonly string Text = text;

    /// <summary>The workbook between the brackets; null for this workbook.</summary>
    public readonly string? Book = book;

    /// <summary>Whether nothing stands before the exclamation mark: the sheet a name is used on, and from a macro sheet the active one (!A1).</summary>
    public bool IsActive => Book == null && First == null;

    /// <summary>The sheet, or the first of a range of sheets; null where a workbook alone is named ([1]!Name).</summary>
    public readonly string? First = first;

    /// <summary>The last of a range of sheets, null for one sheet.</summary>
    public readonly string? Last = last;

    internal object? Bound;
    internal int BoundVersion = -1;
}

enum RefKind : byte
{
    Cell,
    Area,
    /// <summary>Whole columns, A:C.</summary>
    Columns,
    /// <summary>Whole rows, 1:3.</summary>
    Rows,
}

/// <summary>
/// A reference to a cell or a rectangle of cells. A coordinate written with a dollar sign is the row or column itself;
/// one without is kept as its distance from the cell the formula was written for, so the same formula in another cell
/// points to other cells.
/// </summary>
sealed class RefNode : Node
{
    public SheetPrefix? Sheet;
    public RefKind Kind;
    public int Row1, Column1, Row2, Column2;
    public bool RowAbsolute1, ColumnAbsolute1, RowAbsolute2, ColumnAbsolute2;

    /// <summary>A coordinate at a cell: itself where it is absolute, else the cell's plus the distance, around the sheet's edge.</summary>
    public static int At(int value, bool absolute, int origin, int size) => absolute ? value : (origin + value) & (size - 1);

    /// <summary>The cells the reference names for a formula in a cell, the corners in order.</summary>
    public RangeRef Resolve(int row, int column)
    {
        var r1 = Kind == RefKind.Columns ? 0 : At(Row1, RowAbsolute1, row, Grid.Rows);
        var r2 = Kind == RefKind.Columns ? Grid.Rows - 1 : At(Row2, RowAbsolute2, row, Grid.Rows);
        var c1 = Kind == RefKind.Rows ? 0 : At(Column1, ColumnAbsolute1, column, Grid.Columns);
        var c2 = Kind == RefKind.Rows ? Grid.Columns - 1 : At(Column2, ColumnAbsolute2, column, Grid.Columns);
        return new RangeRef(Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2));
    }
}

/// <summary>A name: a defined name, a parameter of LET or LAMBDA, or a name nothing defines.</summary>
sealed class NameNode(SheetPrefix? sheet, string name) : Node
{
    public readonly SheetPrefix? Sheet = sheet;
    public readonly string Name = name;

    /// <summary>Whether it was typed between apostrophes, as a name is shown that would be a row or a column by its number without them (='z' in German).</summary>
    public bool Quoted { get; init; }

    internal object? Bound;
    internal int BoundVersion = -1;
}

/// <summary>A reference into a table, Table1[[#This Row],[Amount]]: the table's name and what the brackets say, as written.</summary>
sealed class TableRefNode(string? table, string specifier) : Node
{
    public readonly string? Table = table;

    /// <summary>The brackets with what they hold.</summary>
    public readonly string Specifier = specifier;
    internal object? Bound;
    internal int BoundVersion = -1;
}

/// <summary>A formula read into its parts, with the whitespace after its last part.</summary>
sealed class ParsedFormula(Node root, string trailing)
{
    public readonly Node Root = root;
    public readonly string Trailing = trailing;

    /// <summary>Whether its cells were read as names, because LET or LAMBDA gives a name that is a cell's (see <see cref="FormulaParser"/>).</summary>
    public bool CellsAreNames { get; init; }
}
