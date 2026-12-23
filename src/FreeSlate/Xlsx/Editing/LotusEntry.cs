using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Makes Excel's formula of one typed as Lotus 1-2-3 had them, on a sheet that takes such (<see cref="Worksheet.LotusEntry"/>),
/// as Excel does it (measured: tests/corpus/xlsx/questions/make/24-lotus.txt). A formula begins with a plus sign, an at sign
/// before a function, or the equals sign: -A1 and A1+1 stay the texts they are, as does everything that does not read as a
/// formula. A name that stands for cells of the formula's own sheet, and for the same ones wherever it is used, becomes these
/// cells: =Rate is =B1, $Rate is $B$1.
/// </summary>
sealed class LotusEntry : NodeRewriter
{
    readonly Worksheet sheet;
    readonly int row, column;

    LotusEntry(Worksheet sheet, int row, int column) => (this.sheet, this.row, this.column) = (sheet, row, column);

    /// <summary>Whether a typed text can be a formula by these rules.</summary>
    public static bool Begins(string text) => text.Length > 1 && text[0] is '+' or '@' or '=';

    /// <summary>The formula a typed text stands for, as a user of the workbook's language types it into Excel, with its equals sign; null where it is none.</summary>
    public static string? Read(Worksheet sheet, int row, int column, string text)
    {
        var typed = text[0] == '+' ? text[1..] : text;
        if (typed.Length == 0 || typed[0] == '=' && text[0] == '+')
            return null;
        var culture = sheet.Workbook.Culture;
        try
        {
            var root = TypedFormula.Read(typed, row, column, culture, lotus: true).Root;
            // 1,000 joins no references.
            if (root is BinaryNode { Op: BinaryOp.Union, Left: NumberNode } or BinaryNode { Op: BinaryOp.Union, Right: NumberNode })
                return null;
            return "=" + FormulaWriter.Show(new ParsedFormula(new LotusEntry(sheet, row, column).Visit(root), ""), row, column, culture);
        }
        catch (FormulaException)
        {
            return null;
        }
    }

    protected override Node Reference(RefNode node) => node;

    protected override Node Named(NameNode node)
    {
        var absolute = node.Name.StartsWith('$');
        var name = absolute ? node.Name[1..] : node.Name;
        if (node.Sheet is not { Book: not null } and not { Last: not null }
            && sheet.Workbook.Names.Find(name, node.Sheet is { First: { } first } ? sheet.Workbook.Sheet(first) : sheet) is { } defined
            && FormulaParser.TryParse(defined.Formula, 0, 0) is { Root: RefNode { RowAbsolute1: true, RowAbsolute2: true, ColumnAbsolute1: true, ColumnAbsolute2: true } cells }
            && cells.Sheet is { Book: null, Last: null, First: { } owner } && owner.Equals(sheet.Name, StringComparison.OrdinalIgnoreCase))
        {
            // Whole columns name all rows and whole rows all columns, whatever is relative in them.
            var (rows, columns) = (absolute || cells.Kind == RefKind.Columns, absolute || cells.Kind == RefKind.Rows);
            return new RefNode
            {
                Sheet = node.Sheet, Kind = cells.Kind, Space = node.Space,
                Row1 = rows ? cells.Row1 : cells.Row1 - row, Row2 = rows ? cells.Row2 : cells.Row2 - row, RowAbsolute1 = rows, RowAbsolute2 = rows,
                Column1 = columns ? cells.Column1 : cells.Column1 - column, Column2 = columns ? cells.Column2 : cells.Column2 - column, ColumnAbsolute1 = columns, ColumnAbsolute2 = columns,
            };
        }
        return absolute ? throw new FormulaException($"'{node.Name}' names no cells", 0) : node;
    }

    /// <summary>
    /// Excel's function for one of Lotus': the places Lotus counts from zero are one more (@MID("abc",1,1) is
    /// MID("abc",2,1)), and a few stand for something else.
    /// </summary>
    protected override Node Called(FunctionNode function)
    {
        if (!function.Name.StartsWith('@'))
            return function;
        var (name, given) = (function.Name[1..], function.Arguments);
        var count = given.Length;
        switch (name)
        {
            case "TODAY":
                return Made("INT", Made("NOW"));
            case "VALUE":
                // What Excel makes of it, though it is no number then: @VALUE("5") is INDIRECT("5"), a wrong reference.
                return Made("INDIRECT", given);
            case "YEAR":
                // Years are counted from 1900: 99 is 1999.
                return new ParenNode(new BinaryNode(BinaryOp.Subtract, Made("YEAR", given), Number(1900), ""), "") { Space = function.Space };
            case "FIND" when count == 3:
                return new ParenNode(new BinaryNode(BinaryOp.Subtract, Made("FIND", given[0], given[1], OneMore(given[2])), Number(1), ""), "") { Space = function.Space };
            case "IRR" when count == 2:
                return Made("IRR", given[1], given[0]);
            case "INDEX" when count is 2 or 3:
                // The column before the row.
                return Made("INDEX", given[0], count == 2 ? new UnaryNode('+', Number(1)) : OneMore(given[2]), OneMore(given[1]));
            case "FIND" or "IRR" or "INDEX" or "SEARCH" or "VLOOKUP" or "HLOOKUP" when count != 3 || name == "IRR":
                throw new FormulaException($"@{name} has other arguments", 0);
            default:
                var place = name switch
                {
                    "CHOOSE" => 0,
                    "MID" or "REPLACE" => 1,
                    "VLOOKUP" or "HLOOKUP" or "SEARCH" => 2,
                    // The field of a database by its number.
                    "DSUM" or "DCOUNT" or "DCOUNTA" or "DMAX" or "DMIN" or "DAVERAGE" or "DSTDEV" or "DSTDEVP" or "DVAR" or "DVARP" or "DGET"
                        when count > 1 && given[1] is not TextNode => 1,
                    _ => -1,
                };
                if (place >= 0 && place < count)
                {
                    given = (Node[])given.Clone();
                    given[place] = OneMore(given[place]);
                }
                return new FunctionNode(name, given, function.CloseSpace) { Space = function.Space, Gaps = function.Gaps };
        }

        FunctionNode Made(string called, params Node[] arguments) => new(called, arguments, "") { Space = called is "INT" or "INDIRECT" or "IRR" or "INDEX" ? function.Space : "" };
    }

    static NumberNode Number(double value) => new(value, Culture.EnUS.General(value, 21));

    /// <summary>
    /// An argument and one more, written as Excel does: 2 for 1, A1+1 for A1, A1 for A1-1, (A1=1)+1 where the sum would bind
    /// more than what stands there.
    /// </summary>
    static Node OneMore(Node argument)
    {
        switch (argument)
        {
            case NumberNode number:
                return new NumberNode(number.Value + 1, Culture.EnUS.General(number.Value + 1, 21)) { Space = number.Space };
            case UnaryNode { Op: '-', Operand: NumberNode number }:
                return new NumberNode(1 - number.Value, Culture.EnUS.General(1 - number.Value, 21)) { Space = argument.Space };
            case BinaryNode { Op: BinaryOp.Subtract, Right: NumberNode { Value: 1 } } less:
                return less.Left;
            case MissingNode:
                return new UnaryNode('+', Number(1));
            case BinaryNode { Op: BinaryOp.Concat or BinaryOp.Equal or BinaryOp.NotEqual or BinaryOp.Less or BinaryOp.LessEqual or BinaryOp.Greater or BinaryOp.GreaterEqual }:
                argument = new ParenNode(argument, "");
                break;
        }
        return new BinaryNode(BinaryOp.Add, argument, Number(1), "");
    }

    /// <summary>
    /// Whether a function of Excel's may stand behind an at sign: every one but ADDRESS, by Excel's names (measured with all but
    /// those of loans and depreciation: Excel ends when it is given @PMT or @RATE. They are left out here, texts stay texts).
    /// </summary>
    public static bool Knows(string name) => name.Length > 0 && Functions.Find(name) is { } known && !unknown.Contains(known.Name);

    /// <summary>The functions without arguments, whose parentheses Lotus does not write: @PI.</summary>
    public static bool StandsAlone(string name) => name.ToUpperInvariant() is "PI" or "NA" or "TRUE" or "FALSE" or "RAND" or "TODAY" or "NOW";

    static readonly HashSet<string> unknown = new(StringComparer.OrdinalIgnoreCase) { "ADDRESS", "PMT", "RATE", "PV", "FV", "NPER", "SLN", "SYD", "DDB" };
}
