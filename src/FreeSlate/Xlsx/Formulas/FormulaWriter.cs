using System.Text;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// Writes a formula read into its parts as text again, for the cell that asks: at the cell it was written for it reads
/// as it was written, character by character; at another cell its relative references point elsewhere. Written for a
/// culture it reads as Excel shows it to a user of that language: functions by their names there, the culture's
/// separators and decimal sign, without the prefixes files give newer functions. Either way cells are named by the
/// letters of their columns, or by numbers (R1C1, in the culture's letters).
/// </summary>
static partial class FormulaWriter
{
    /// <summary>The formula as files write it; by numbers, in the file's words with cells named by numbers.</summary>
    public static string Write(ParsedFormula formula, int row, int column, bool byNumbers = false)
    {
        var text = new StringBuilder();
        Write(text, formula.Root, row, column, null, null, byNumbers);
        return text.Append(formula.Trailing).ToString();
    }

    /// <summary>
    /// The formula as Excel shows it in a culture's language; with the parts of a formula of the older kind that take
    /// one value out of several, each has the at sign Excel shows before it.
    /// </summary>
    public static string Show(ParsedFormula formula, int row, int column, Culture culture, HashSet<Node>? cuts = null, bool byNumbers = false)
    {
        var text = new StringBuilder();
        Write(text, formula.Root, row, column, culture, cuts is { Count: > 0 } ? cuts : null, byNumbers);
        return text.Append(formula.Trailing).ToString();
    }

    static void Write(StringBuilder text, Node node, int row, int column, Culture? shown, HashSet<Node>? cuts, bool byNumbers)
    {
        text.Append(node.Space);
        if (cuts != null && shown != null && cuts.Contains(node))
        {
            // One column of a table, cut to the formula's row, reads as the row's cell of the column: Sales[@Amount].
            if (node is TableRefNode one && Calc.Evaluator.IsColumn(one))
            {
                Table(text, new TableRefNode(one.Table, "[[#This Row],[" + one.Specifier[1..^1].Trim() + "]]"), shown);
                return;
            }
            text.Append('@');
        }
        switch (node)
        {
            case NumberNode number:
                if (shown == null)
                    text.Append(number.Text);
                else
                    Number(text, number.Value, number.Text, shown);
                break;
            case TextNode value:
                text.Append('"').Append(value.Value.Replace("\"", "\"\"")).Append('"');
                break;
            case LogicalNode logical:
                text.Append(shown == null ? logical.Text : shown.Logical(logical.Value));
                break;
            case ErrorNode error:
                // A lost reference with what is left of it: the sheet before it (Two!#REF!), the cells after it (#REF!A1).
                if (shown != null && error.Text.LastIndexOf(error.Value.Text(), StringComparison.OrdinalIgnoreCase) is >= 0 and var named)
                {
                    var after = named + error.Value.Text().Length;
                    text.Append(error.Text, 0, named).Append(shown.ErrorText(error.Value)).Append(error.Text, after, error.Text.Length - after);
                }
                else
                    text.Append(error.Text);
                break;
            case ArrayNode array:
                text.Append('{');
                for (var i = 0; i < array.Texts.Length; i++)
                {
                    if (i > 0)
                        text.Append(i % array.Columns == 0 ? shown?.ArrayRowSeparator ?? ';' : shown?.ArrayColumnSeparator ?? ',');
                    if (shown == null)
                        text.Append(array.Texts[i]);
                    else
                    {
                        // Each item as the culture writes it, without the blanks that stood around it.
                        var item = array.Texts[i].AsSpan().Trim();
                        var constant = array.Items[i];
                        if (constant.Kind == ValueKind.Number)
                            Number(text, constant.Number, item.ToString(), shown);
                        else if (constant.Kind == ValueKind.Logical)
                            text.Append(shown.Logical(constant.Logical));
                        else if (constant.Kind == ValueKind.Error)
                            text.Append(shown.ErrorText(constant.Error));
                        else
                            text.Append(item);
                    }
                }
                text.Append('}');
                break;
            case UnaryNode unary:
                text.Append(unary.Op);
                Write(text, unary.Operand, row, column, shown, cuts, byNumbers);
                break;
            case PostfixNode postfix:
                Write(text, postfix.Operand, row, column, shown, cuts, byNumbers);
                text.Append(postfix.OpSpace).Append(postfix.Op);
                break;
            case BinaryNode binary:
                // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                var chain = new Stack<BinaryNode>();
                Node first = binary;
                while (first is BinaryNode link)
                {
                    chain.Push(link);
                    first = link.Left;
                }
                // A range or the cells two ranges share, cut to one value inside a longer calculation: the sign stands before its first part.
                if (cuts != null)
                {
                    foreach (var inner in chain)
                    {
                        if (!ReferenceEquals(inner, binary) && cuts.Contains(inner))
                        {
                            text.Append('@');
                            break;
                        }
                    }
                }
                Write(text, first, row, column, shown, cuts, byNumbers);
                while (chain.TryPop(out var link))
                {
                    text.Append(link.OpSpace);
                    if (shown != null && link.Op == BinaryOp.Union)
                        text.Append(shown.ListSeparator);
                    else
                        text.Append(Operator(link.Op));
                    Write(text, link.Right, row, column, shown, cuts, byNumbers);
                }
                break;
            case ParenNode paren:
                text.Append('(');
                Write(text, paren.Inner, row, column, shown, cuts, byNumbers);
                text.Append(paren.CloseSpace).Append(')');
                break;
            case MissingNode:
                break;
            case ShownNode instead:
                text.Append(instead.Text);
                break;
            case FunctionNode function:
                if (shown != null && function.Arguments.Length == 1 && Calc.Functions.Plain(function.Name) is var plain
                    && (plain.Equals("SINGLE", StringComparison.OrdinalIgnoreCase) || plain.Equals("ANCHORARRAY", StringComparison.OrdinalIgnoreCase)))
                {
                    // The two functions files write for what users type as signs: @A1:A3 and A1#.
                    if (plain.Length == 6)
                        text.Append('@');
                    Write(text, function.Arguments[0], row, column, shown, cuts, byNumbers);
                    if (plain.Length != 6)
                        text.Append('#');
                    break;
                }
                if (shown != null && FormulaParser.FieldOf(function) is var (held, field, bracketed))
                {
                    // A field, A1.Population; that of a defined name always in brackets, and a calculation without parentheses, though
                    // it needs them to be typed (measured, =A1+1.Name for _FV(A1+1,"Name")).
                    bracketed |= held is NameNode holder && !holder.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase);
                    Write(text, held, row, column, shown, cuts, byNumbers);
                    text.Append('.').Append(FormulaParser.FieldName(field, bracketed));
                    break;
                }
                // A function of Excel's by its name in the culture, in capitals however it was written; any other name as it is.
                if (shown == null)
                    text.Append(byNumbers && CellName(function.Name) is { } called ? called : function.Name);
                else if (Calc.Functions.Find(function.Name) is { } known)
                    text.Append(shown.FunctionName(known.Name));
                else if (function.Name.LastIndexOf('!') is > 0 and var mark)
                {
                    Sheets(text, FormulaParser.PrefixOf(function.Name[..mark]), shown, byNumbers);
                    Name(text, function.Name[(mark + 1)..], shown, byNumbers);
                }
                else if (Calc.Functions.Plain(function.Name) is var given && ReferenceEquals(given, function.Name))
                    Name(text, shown.FunctionName(given), shown, byNumbers);
                else
                    text.Append(shown.FunctionName(Calc.Evaluator.Parameter(given)));
                Arguments(text, function.Arguments, function.Gaps, function.CloseSpace, row, column, shown, cuts, byNumbers);
                break;
            case CallNode call:
                Write(text, call.Target, row, column, shown, cuts, byNumbers);
                Arguments(text, call.Arguments, call.Gaps, call.CloseSpace, row, column, shown, cuts, byNumbers);
                break;
            case RefNode reference:
                Reference(text, reference, row, column, shown, byNumbers);
                break;
            case NameNode name:
                if (name.Sheet != null)
                    Sheets(text, name.Sheet, shown, byNumbers);
                // The data of another program, by a name that is none of a cell's.
                if (name.Quoted && name.Sheet?.Book != null)
                    text.Append('\'').Append(name.Name.Replace("'", "''")).Append('\'');
                else if (shown == null)
                    text.Append(byNumbers && DefinedNames.Plain(name.Name) is var bare && bare.Length < name.Name.Length
                        ? FormulaParser.IsLogical(bare) || Culture.EnUS.IsByNumbers(bare) ? "'" + bare + "'" : bare : name.Name);
                else if (name.Name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase))
                    text.Append('[').Append(name.Name, 6, name.Name.Length - 6).Append(']');
                else if (name.Name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase))
                    // A function given to another by its name alone, in the culture's language.
                    text.Append(shown.FunctionName(name.Name[7..]));
                else
                    Name(text, name.Name, shown, byNumbers);
                break;
            case TableRefNode table:
                if (shown == null)
                    text.Append(table.Table).Append(table.Specifier);
                else
                    Table(text, table, shown);
                break;
            default:
                throw new InvalidOperationException($"A formula part of an unknown kind: {node.GetType().Name}");
        }
    }

    static void Arguments(StringBuilder text, Node[] arguments, string[]? gaps, string close, int row, int column, Culture? shown, HashSet<Node>? cuts, bool byNumbers)
    {
        text.Append('(');
        for (var i = 0; i < arguments.Length; i++)
        {
            if (i > 0)
            {
                // Excel shows no blanks between an argument and the separator after it.
                if (shown == null && gaps != null && i - 1 < gaps.Length)
                    text.Append(gaps[i - 1]);
                text.Append(shown?.ListSeparator ?? ',');
            }
            Write(text, arguments[i], row, column, shown, cuts, byNumbers);
        }
        text.Append(close).Append(')');
    }

    /// <summary>
    /// A number as a formula shows it: its fifteen digits written out where that takes no more than twenty-one
    /// characters (0.0000001 for 1E-7), else with an exponent (1E+21), with the culture's decimal sign.
    /// </summary>
    static void Number(StringBuilder text, double value, string written, Culture shown)
    {
        _ = written;
        text.Append(Number(value, shown));
    }

    /// <summary>A number as a formula shows it.</summary>
    public static string Number(double value, Culture shown) => shown.General(value, 21);

    /// <summary>
    /// A reference into a table as Excel shows it: the words for the table's parts in the culture's language, the
    /// culture's separator between the items (and no blanks before it), the formula's own row as an at sign
    /// (Sales[@Amount]) where files write [#This Row], one item alone in the table's brackets without brackets of its
    /// own, and brackets around nothing left out.
    /// </summary>
    static void Table(StringBuilder text, TableRefNode table, Culture shown)
    {
        text.Append(table.Table);
        var specifier = table.Specifier;
        if (specifier.Length < 2 || specifier[0] != '[' || specifier[^1] != ']')
        {
            text.Append(specifier);
            return;
        }
        var inner = specifier.AsSpan(1, specifier.Length - 2);
        if (inner.Trim().Length == 0)
            return;
        if (!StructuredReference.Opens(inner))
        {
            // One item without brackets of its own: a part's word, a column's name, the at sign with or without a
            // column; the formula's own row alone is the at sign.
            text.Append('[').Append(inner.Trim(' ').Equals("#This Row", StringComparison.OrdinalIgnoreCase) ? "@" : Word(inner.ToString(), shown)).Append(']');
            return;
        }
        // What stands between the outer brackets, piece by piece: blanks (' '), items in brackets ('i'), commas, colons, the at sign.
        var pieces = new List<(char Kind, string Text)>();
        for (var at = 0; at < inner.Length;)
        {
            var c = inner[at];
            if (c == ' ')
            {
                var start = at;
                while (at < inner.Length && inner[at] == ' ')
                    at++;
                pieces.Add((' ', inner[start..at].ToString()));
            }
            else if (c == '[')
            {
                var start = ++at;
                while (at < inner.Length && inner[at] != ']')
                    at += inner[at] == '\'' ? 2 : 1;
                at = Math.Min(at, inner.Length);
                pieces.Add(('i', inner[start..at].ToString()));
                at++;
            }
            else
            {
                pieces.Add((c is ',' or ':' or '@' ? c : 'x', c.ToString()));
                at++;
            }
        }
        // The formula's own row: the at sign, or the words files write for it, which go with the comma after them.
        var thisRow = false;
        for (var i = 0; i < pieces.Count; i++)
        {
            if (pieces[i].Kind == '@')
            {
                thisRow = true;
                pieces.RemoveAt(i--);
            }
            else if (pieces[i].Kind == 'i' && pieces[i].Text.Equals("#This Row", StringComparison.OrdinalIgnoreCase))
            {
                thisRow = true;
                pieces.RemoveAt(i);
                while (i < pieces.Count && pieces[i].Kind == ' ')
                    pieces.RemoveAt(i);
                if (i < pieces.Count && pieces[i].Kind == ',')
                    pieces.RemoveAt(i);
                i--;
            }
        }
        var items = 0;
        foreach (var piece in pieces)
            items += piece.Kind == 'i' ? 1 : 0;
        text.Append('[');
        if (thisRow)
            text.Append('@');
        if (items == 1 && pieces.Count == 1 && (thisRow ? Bare(pieces[0].Text) : !pieces[0].Text.StartsWith(' ') && !pieces[0].Text.EndsWith(' ')))
            text.Append(Word(pieces[0].Text, shown));
        else
        {
            for (var i = 0; i < pieces.Count; i++)
            {
                var (kind, piece) = pieces[i];
                if (kind == ' ' && i + 1 < pieces.Count && pieces[i + 1].Kind == ',')
                    continue;
                if (kind == ',')
                    text.Append(shown.ListSeparator);
                else if (kind == 'i')
                    text.Append('[').Append(Word(piece, shown)).Append(']');
                else
                    text.Append(piece);
            }
        }
        text.Append(']');

        // A part's word in the culture's language; a column's name as it is.
        static string Word(string item, Culture shown) => item.Trim().ToUpperInvariant() switch
        {
            "#ALL" => shown.TableAll,
            "#DATA" => shown.TableData,
            "#HEADERS" => shown.TableHeaders,
            "#TOTALS" => shown.TableTotals,
            _ => item,
        };

        // A column's name that stands after the at sign without brackets of its own: letters, digits and underscores alone.
        static bool Bare(string name)
        {
            foreach (var c in name)
            {
                if (!char.IsLetterOrDigit(c) && c != '_')
                    return false;
            }
            return name.Length > 0;
        }
    }

    static string Operator(BinaryOp op) => op switch
    {
        BinaryOp.Equal => "=",
        BinaryOp.NotEqual => "<>",
        BinaryOp.Less => "<",
        BinaryOp.LessEqual => "<=",
        BinaryOp.Greater => ">",
        BinaryOp.GreaterEqual => ">=",
        BinaryOp.Concat => "&",
        BinaryOp.Add => "+",
        BinaryOp.Subtract => "-",
        BinaryOp.Multiply => "*",
        BinaryOp.Divide => "/",
        BinaryOp.Power => "^",
        BinaryOp.Union => ",",
        BinaryOp.Range => ":",
        _ => "",
    };

    /// <summary>
    /// The names of sheets and the exclamation mark behind them: as a file writes them, or as Excel shows them, between
    /// quotes where a name would read as something else in the language and the way cells are named (measured: Z!A1 is
    /// ='Z'!A1 in German, 'TRUE'!A1 is =TRUE!A1 there, 'A1'!A1 is =A1!R1C1 by numbers). Those of another workbook stay
    /// as they are written. Sheets from one to the same are that one (Excel writes One:One!A1 as One!A1).
    /// </summary>
    static void Sheets(StringBuilder text, SheetPrefix sheets, Culture? shown, bool byNumbers)
    {
        var last = sheets.Last;
        if (sheets.Book == null && last != null && string.Equals(sheets.First, last, StringComparison.OrdinalIgnoreCase))
            last = null;
        if (sheets.Book != null || sheets.First is not { } first || shown == null && !byNumbers && last == sheets.Last)
            text.Append(sheets.Text);
        else
        {
            var culture = shown ?? Culture.EnUS;
            var plain = culture.SheetName(first, byNumbers) == first && (last == null || culture.SheetName(last, byNumbers) == last);
            if (!plain)
                text.Append('\'');
            text.Append(plain ? first : first.Replace("'", "''"));
            if (last != null)
                text.Append(':').Append(plain ? last : last.Replace("'", "''"));
            if (!plain)
                text.Append('\'');
        }
        text.Append('!');
    }

    static void Reference(StringBuilder text, RefNode reference, int row, int column, Culture? shown, bool byNumbers)
    {
        if (reference.Sheet != null)
            Sheets(text, reference.Sheet, shown, byNumbers);
        var (r1, r1Absolute) = (RefNode.At(reference.Row1, reference.RowAbsolute1, row, Grid.Rows), reference.RowAbsolute1);
        var (r2, r2Absolute) = (RefNode.At(reference.Row2, reference.RowAbsolute2, row, Grid.Rows), reference.RowAbsolute2);
        var (c1, c1Absolute) = (RefNode.At(reference.Column1, reference.ColumnAbsolute1, column, Grid.Columns), reference.ColumnAbsolute1);
        var (c2, c2Absolute) = (RefNode.At(reference.Column2, reference.ColumnAbsolute2, column, Grid.Columns), reference.ColumnAbsolute2);
        // Moved to another cell the corners may have changed sides: the smaller coordinate is written first, each with its own dollar sign.
        if (r1 > r2)
            (r1, r1Absolute, r2, r2Absolute) = (r2, r2Absolute, r1, r1Absolute);
        if (c1 > c2)
            (c1, c1Absolute, c2, c2Absolute) = (c2, c2Absolute, c1, c1Absolute);
        // An area across every column is written as whole rows, one down every row as whole columns, as Excel shows and
        // writes them (measured, core/40-whole): A1:A1048576 is A:A, $A$1:$XFD$1 is $1:$1, A1:XFD1048576 is 1:1048576
        // and A:XFD is $1:$1048576; but only where both ends have a dollar sign or none ($A1:XFD1 and A$1:A1048576 stay,
        // $A1:XFD1048576 is $A:XFD). The reference keeps its coordinates: copied, relative ones move and may leave the
        // sheet (measured: A1:XFD1 copied two columns to the right is #REF!).
        var kind = reference.Kind;
        if (kind is RefKind.Area or RefKind.Columns && c1 == 0 && c2 == Grid.Columns - 1 && c1Absolute == c2Absolute)
            kind = RefKind.Rows;
        else if (kind == RefKind.Area && r1 == 0 && r2 == Grid.Rows - 1 && r1Absolute == r2Absolute)
            kind = RefKind.Columns;
        if (byNumbers)
        {
            ByNumbers(text, kind, new Corner(r1, r1Absolute, c1, c1Absolute), new Corner(r2, r2Absolute, c2, c2Absolute), row, column, shown ?? Culture.EnUS);
            return;
        }
        switch (kind)
        {
            case RefKind.Cell:
                Column(text, c1, c1Absolute);
                Row(text, r1, r1Absolute);
                break;
            case RefKind.Area:
                Column(text, c1, c1Absolute);
                Row(text, r1, r1Absolute);
                text.Append(':');
                Column(text, c2, c2Absolute);
                Row(text, r2, r2Absolute);
                break;
            case RefKind.Columns:
                Column(text, c1, c1Absolute);
                text.Append(':');
                Column(text, c2, c2Absolute);
                break;
            default:
                Row(text, r1, r1Absolute);
                text.Append(':');
                Row(text, r2, r2Absolute);
                break;
        }
    }

    static void Column(StringBuilder text, int column, bool absolute)
    {
        if (absolute)
            text.Append('$');
        Span<char> letters = stackalloc char[4];
        text.Append(letters[..CellRef.WriteColumn(letters, column)]);
    }

    static void Row(StringBuilder text, int row, bool absolute)
    {
        if (absolute)
            text.Append('$');
        text.Append(row + 1);
    }
}
