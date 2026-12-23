using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The number format a formula typed into a cell brings along: that of the first cell it adds, takes away or hands to a
/// function like SUM or ROUND, or the one a function has for its results (a date for TODAY, money for PMT, a percentage
/// for IRR). Whatever multiplies, divides or joins brings none, and a date taken from a date is a number of days.
/// Measured from Excel 16 (tests/corpus/xlsx/questions/taken).
/// </summary>
sealed class BroughtFormat
{
    readonly Worksheet sheet;
    readonly int row, column;

    /// <summary>The first format met, and how many dates.</summary>
    string? code;
    int dates;

    /// <summary>Whether what is read stands inside a function: a field brings nothing there (measured: =SUM(A5.Pop), =ROUND(A5.Pop,1)).</summary>
    bool inside;

    BroughtFormat(Worksheet sheet, int row, int column) => (this.sheet, this.row, this.column) = (sheet, row, column);

    /// <summary>The format's code; null where the formula brings none.</summary>
    /// <param name="root">The formula as it was typed, its at signs too.</param>
    public static string? Of(Worksheet sheet, int row, int column, Node root)
    {
        var found = new BroughtFormat(sheet, row, column);
        return found.Read(root) && !(found.dates > 1 && IsDate(found.code!)) ? found.code : null;
    }

    /// <summary>Whether a formula makes a link for certain: HYPERLINK stands in it, and in no part it may pass over (measured with IF and IFERROR).</summary>
    public static bool IsLink(Node node) => node switch
    {
        ParenNode paren => IsLink(paren.Inner),
        UnaryNode unary => IsLink(unary.Operand),
        PostfixNode postfix => IsLink(postfix.Operand),
        BinaryNode binary => IsLink(binary.Left) || IsLink(binary.Right),
        FunctionNode function => Calc.Functions.Find(function.Name)?.Name switch
        {
            "HYPERLINK" => true,
            "IF" or "IFERROR" or "IFNA" or "IFS" or "CHOOSE" or "SWITCH" => false,
            _ => Array.Exists(function.Arguments, IsLink),
        },
        _ => false,
    };

    /// <summary>Reads a part of the formula; false where it makes the whole a plain number.</summary>
    bool Read(Node node)
    {
        switch (node)
        {
            case RefNode { Sheet: null } reference:
            {
                var range = reference.Resolve(row, column);
                Met(sheet.Style(range.Row, range.Column).NumberFormatCode);
                return true;
            }
            case ParenNode paren:
                return Read(paren.Inner);
            case UnaryNode { Op: '+' or '-' } unary:
                return Read(unary.Operand);
            case UnaryNode:
                return true;
            case BinaryNode { Op: BinaryOp.Add or BinaryOp.Subtract } sum:
            {
                var left = Read(sum.Left);
                return Read(sum.Right) && left;
            }
            case BinaryNode { Op: BinaryOp.Concat or BinaryOp.Multiply or BinaryOp.Divide or BinaryOp.Power }:
            case PostfixNode { Op: '%' }:
                return false;
            case FunctionNode function:
                return Read(function);
            default:
                return true;
        }
    }

    /// <summary>
    /// The value a field is read from, as far as the formula tells: that of a reference's first cell, or a field of it
    /// (measured: (A5).Pop, INDEX(A1:A5,5).Pop and LET(x,A5,x.Pop) bring nothing).
    /// </summary>
    RichValue? Of(Node node) => node switch
    {
        RefNode { Sheet: null } reference when reference.Resolve(row, column) is var range => sheet[range.Row, range.Column].Rich,
        FunctionNode function when Field(function) is var (value, name) => Of(value)?.Field(name).Rich,
        _ => null,
    };

    /// <summary>The value and the name of a field a formula reads, with a dot or with the function FIELDVALUE.</summary>
    static (Node Value, string Name)? Field(FunctionNode function) => FormulaParser.FieldOf(function) is var (value, name, _) ? (value, name)
        : function.Arguments is [var held, TextNode field] && Calc.Functions.Plain(function.Name).Equals("FIELDVALUE", StringComparison.OrdinalIgnoreCase) ? (held, field.Value) : null;

    bool Read(FunctionNode function)
    {
        // A field brings the format its entity shows it in (measured for =A1.Pop, =A1.Pop+1, =A1:A2.Pop and =FIELDVALUE(A1,"Pop")).
        if (Field(function) is var (held, field))
        {
            if (!inside && Of(held)?.FormatOf(field) is { } format && NumberFormat.TryParse(format, out _))
                Met(format);
            return true;
        }
        switch (Calc.Functions.Find(function.Name)?.Name)
        {
            case "TODAY" or "DATE":
                Met(NumberFormat.BuiltIn(14, Culture.EnUS).Code);
                return true;
            case "NOW":
                Met(NumberFormat.BuiltIn(22, Culture.EnUS).Code);
                return true;
            case "TIME":
                Met(NumberFormat.BuiltIn(18, Culture.EnUS).Code);
                return true;
            case "PMT" or "PV" or "FV" or "IPMT" or "PPMT" or "NPV" or "SLN" or "SYD" or "DB" or "DDB" or "VDB":
                Met(NumberFormat.FiledBuiltIn(8, sheet.Workbook.Culture)!);
                return true;
            case "RATE" or "IRR" or "MIRR":
                Met(NumberFormat.BuiltIn(9, Culture.EnUS).Code);
                return true;
            case "SUM" or "AVERAGE" or "MEDIAN" or "MAX" or "MIN" or "ROUND" or "ROUNDUP" or "ROUNDDOWN" or "INT" or "TRUNC" or "MOD":
            {
                var inner = new BroughtFormat(sheet, row, column) { inside = true };
                var plain = false;
                foreach (var argument in function.Arguments)
                    plain |= !inner.Read(argument);
                // A product among the arguments: the function is a number like any other to what stands around it.
                if (!plain && inner.code != null)
                {
                    code ??= inner.code;
                    dates += inner.dates;
                }
                return true;
            }
            default:
            {
                // What another function reads does not show, but a product in it does to what stands around it.
                var hidden = new BroughtFormat(sheet, row, column);
                return Array.TrueForAll(function.Arguments, a => a is BinaryNode { Op: <= BinaryOp.GreaterEqual } || hidden.Read(a));
            }
        }
    }

    void Met(string met)
    {
        if (NumberFormat.Parse(met).IsGeneral)
            return;
        code ??= met;
        if (IsDate(met))
            dates++;
    }

    /// <summary>Whether a format shows days, months or years: one of hours and minutes alone is no date's.</summary>
    public static bool IsDate(string code) => NumberFormat.Parse(code).IsDateTime && (Holds(code, "ydYD") || !Holds(code, "hsHS"));

    /// <summary>Whether a format's code has one of some characters outside of texts, brackets and escapes.</summary>
    public static bool Holds(string code, string characters)
    {
        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] is '\\' or '_' or '*')
                i++;
            else if (code[i] is '"')
                i = code.IndexOf('"', i + 1) is >= 0 and var close ? close : code.Length;
            else if (characters.Contains(code[i]))
                return true;
        }
        return false;
    }
}
