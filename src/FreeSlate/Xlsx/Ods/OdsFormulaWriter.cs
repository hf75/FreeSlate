using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Formulas of a workbook as OpenDocument spreadsheets hold them (OpenFormula, ODF 1.3 part 4), written from their
/// parts as Excel writes them saving a file as .ods (measured with every function): references in brackets with a dot
/// before the cell (Sheet1!A1:B2 is [$Sheet1.A1:.B2]), semicolons between arguments, ~ for the union, ! for the
/// intersection, {1;2|3;4} for an array, the functions by OpenFormula's names (STDEV.S is STDEV, CHIDIST is
/// LEGACY.CHIDIST), those it has none for with COM.MICROSOFT. before Excel's, references into tables as the cells they
/// name. What OpenFormula has no words for is not written: LAMBDA and the functions that take one.
/// </summary>
sealed class OdsFormulaWriter
{
    readonly Workbook book;
    readonly Worksheet? sheet;
    readonly int row, column;
    readonly StringBuilder text = new();
    bool unknown, forName, forRule;

    OdsFormulaWriter(Workbook book, Worksheet? sheet, int row, int column) => (this.book, this.sheet, this.row, this.column) = (book, sheet, row, column);

    /// <summary>The formula without a namespace and equals sign, for a cell of a sheet; null where OpenFormula has no words for it.</summary>
    /// <param name="named">Whether it is what a name stands for: what names no sheet there is taken on that of the cell that uses the name.</param>
    public static string? Write(Workbook book, Worksheet? sheet, ParsedFormula formula, int row, int column, bool named = false)
    {
        var writer = new OdsFormulaWriter(book, sheet, row, column) { forName = named };
        writer.Node(formula.Root);
        return writer.unknown ? null : writer.text.Append(formula.Trailing).ToString();
    }

    /// <summary>The same for a formula as a file has it; null also for a text that is none.</summary>
    /// <param name="ruled">Whether it is one of a rule: Excel opens no file with a validation that names a sheet which is not there (measured), so that such a reference is the error it stands for.</param>
    public static string? Write(Workbook book, Worksheet? sheet, string formula, int row, int column, bool ruled = false)
    {
        if (FormulaParser.TryParse(formula, row, column) is not { } parsed)
            return null;
        var writer = new OdsFormulaWriter(book, sheet, row, column) { forRule = ruled };
        writer.Node(parsed.Root);
        return writer.unknown ? null : writer.text.Append(parsed.Trailing).ToString();
    }

    /// <summary>
    /// The cell a name's formula is told from: the first from which none of its references that move with the cell goes over the sheet's edge, as Excel has them (one to the cell
    /// above is A1048576, told from A1). LibreOffice knows no way around the edge; Excel takes every formula as told from A1, whatever the file says (both measured).
    /// </summary>
    public static CellRef Origin(ParsedFormula formula)
    {
        var reach = new Reach();
        reach.Of(formula.Root);
        return new(-reach.Up, -reach.Left);
    }

    /// <summary>Looks how far up and to the left the references of a formula go that move with the cell.</summary>
    sealed class Reach : NodeRewriter
    {
        public int Up, Left;

        public void Of(Node root) => Visit(root);

        protected override Node Reference(RefNode node)
        {
            static int Way(int value, bool absolute, int size) => absolute || (value & (size - 1)) < size / 2 ? 0 : (value & (size - 1)) - size;
            var area = node.Kind != RefKind.Cell;
            if (node.Kind != RefKind.Columns)
                Up = Math.Min(Up, Math.Min(Way(node.Row1, node.RowAbsolute1, Grid.Rows), area ? Way(node.Row2, node.RowAbsolute2, Grid.Rows) : 0));
            if (node.Kind != RefKind.Rows)
                Left = Math.Min(Left, Math.Min(Way(node.Column1, node.ColumnAbsolute1, Grid.Columns), area ? Way(node.Column2, node.ColumnAbsolute2, Grid.Columns) : 0));
            return node;
        }
    }

    /// <summary>A sheet's name as references write it: in quotes unless it is letters, digits and underscores alone.</summary>
    public static string Quoted(string name)
    {
        var plain = name.Length > 0 && !char.IsAsciiDigit(name[0]);
        foreach (var c in name)
            plain &= char.IsLetterOrDigit(c) || c == '_';
        return plain ? name : "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'";
    }

    /// <summary>Cells as attributes name them, "Sheet1.A1:Sheet1.B2", one cell by itself.</summary>
    public static string Address(Worksheet sheet, RangeRef range, bool absolute = false)
    {
        var dollar = absolute ? "$" : "";
        var name = dollar + Quoted(sheet.Name) + ".";
        string Corner(int r, int c) => name + dollar + CellRef.ColumnName(c) + dollar + (r + 1).ToString(CultureInfo.InvariantCulture);
        return range.IsSingleCell ? Corner(range.Row, range.Column) : Corner(range.Row, range.Column) + ":" + Corner(range.LastRow, range.LastColumn);
    }

    void Node(Node node)
    {
        // The blank that is an intersection's operator is written by the operator.
        text.Append(node.Space);
        switch (node)
        {
            case NumberNode number:
                text.Append(number.Text);
                break;
            case TextNode value:
                text.Append('"').Append(value.Value.Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
                break;
            case LogicalNode logical:
                text.Append(logical.Value ? "TRUE" : "FALSE");
                break;
            case ErrorNode error:
                // A reference lost with its cells keeps the sheet it named.
                text.Append(error.Value != CellError.Reference ? error.Value.Text()
                    : error.Text.EndsWith("!#REF!", StringComparison.Ordinal) && error.Text[..^6].Trim('\'').Replace("''", "'") is { Length: > 0 } of && !of.Contains('[') ? "[" + Quoted(of) + ".#REF!]" : "[.#REF!]");
                break;
            case ArrayNode array:
                text.Append('{');
                for (var i = 0; i < array.Texts.Length; i++)
                {
                    if (i > 0)
                        text.Append(i % array.Columns == 0 ? '|' : ';');
                    text.Append(array.Texts[i].Trim());
                }
                text.Append('}');
                break;
            case UnaryNode { Op: '@' } single:
                Call("COM.MICROSOFT.SINGLE", [single.Operand], "");
                break;
            case UnaryNode unary:
                text.Append(unary.Op);
                Node(unary.Operand);
                break;
            case PostfixNode { Op: '#' } spilled:
                Call("COM.MICROSOFT.ANCHORARRAY", [spilled.Operand], "");
                break;
            case PostfixNode postfix:
                Node(postfix.Operand);
                text.Append(postfix.OpSpace).Append(postfix.Op);
                break;
            case BinaryNode binary:
                {
                    // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                    var chain = new Stack<BinaryNode>();
                    Node first = binary;
                    while (first is BinaryNode link)
                    {
                        chain.Push(link);
                        first = link.Left;
                        if (first is BinaryNode)
                            text.Append(first.Space);
                    }
                    Node(first);
                    while (chain.TryPop(out var link))
                    {
                        text.Append(link.Op == BinaryOp.Intersect ? link.OpSpace.Length > 1 ? link.OpSpace[1..] : "" : link.OpSpace).Append(Operator(link.Op));
                        Node(link.Right);
                    }
                    break;
                }
            case ParenNode paren:
                text.Append('(');
                Node(paren.Inner);
                text.Append(paren.CloseSpace).Append(')');
                break;
            case MissingNode:
                break;
            case FunctionNode function:
                Function(function);
                break;
            case RefNode reference:
                Reference(reference);
                break;
            case NameNode name:
                Name(name);
                break;
            case TableRefNode table:
                Table(table);
                break;
            default:
                unknown = true;
                break;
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
        BinaryOp.Union => "~",
        BinaryOp.Intersect => "!",
        _ => ":",
    };

    void Function(FunctionNode function)
    {
        var name = Functions.Plain(function.Name).ToUpperInvariant();
        if (name is "LAMBDA" or "MAP" or "REDUCE" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY" || function.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase))
        {
            unknown = true;
            return;
        }
        // OpenFormula asks for the bounds before the word whether the result is cumulative (measured: 0 and 1 where Excel's formula has none).
        if (name == "BETA.DIST" && function.Arguments.Length is >= 4 and <= 6)
        {
            var given = function.Arguments;
            Call("BETADIST", [given[0], given[1], given[2], given.Length > 4 ? given[4] : new NumberNode(0, "0"), given.Length > 5 ? given[5] : new NumberNode(1, "1"), given[3]], function.CloseSpace);
            return;
        }
        // Three of the old functions are those of OpenFormula with one argument said that they leave out (both Excel and LibreOffice read them so; measured).
        if (name == "HYPGEOMDIST" && function.Arguments.Length == 4 || name == "LOGNORMDIST" && function.Arguments.Length == 3)
        {
            Call(name, [.. function.Arguments, name == "HYPGEOMDIST" ? new NumberNode(0, "0") : new NumberNode(1, "1")], function.CloseSpace);
            return;
        }
        var known = Functions.Find(function.Name) != null;
        Call(Renamed.TryGetValue(name, out var own) ? own : Microsofts.Contains(name) ? "COM.MICROSOFT." + name : known ? name : function.Name, function.Arguments, function.CloseSpace);
    }

    void Call(string name, Node[] arguments, string close)
    {
        text.Append(name).Append('(');
        for (var i = 0; i < arguments.Length; i++)
        {
            if (i > 0)
                text.Append(';');
            Node(arguments[i]);
        }
        text.Append(close).Append(')');
    }

    void Name(NameNode name)
    {
        // The names of LET and functions named alone keep the prefixes they have in Excel's own files (measured: COM.MICROSOFT.LET(_xlpm.a;2;_xlpm.a*3)
        // and TYPE(_xleta.SUM), written and read so; a LET without the prefixes Excel does not read).
        if (name.Name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) || name.Sheet?.Book is not (null or "0"))
        {
            if (Elsewhere(name) is { } cells)
                Reference(cells);
            else
                unknown = true;
            return;
        }
        // A name of one sheet: the sheet always in quotes and without the $$ Excel writes, which LibreOffice does not read (Excel reads both; measured).
        if (name.Sheet is { First: { } first })
            text.Append('\'').Append(first.Replace("'", "''", StringComparison.Ordinal)).Append("'.").Append(DefinedNames.Plain(name.Name));
        else
            text.Append(DefinedNames.Plain(name.Name));
    }

    /// <summary>The cells a name of another file stands for there, as far as this workbook knows it: neither program finds the values of such a name in a file (measured).</summary>
    RefNode? Elsewhere(NameNode name)
    {
        if (name.Sheet?.Book is not { } number || book.Links.Book(number) is not { } link)
            return null;
        var of = name.Sheet.First is { } first ? link.SheetIndex(first) : -1;
        if (link.Names.Find(n => n.Sheet == of && string.Equals(n.Name, name.Name, StringComparison.OrdinalIgnoreCase)).Formula is not { } formula || ExternalLinks.Range(formula) is not { } cells)
            return null;
        cells.Sheet = new SheetPrefix(cells.Sheet!.Text, number, cells.Sheet.First, cells.Sheet.Last);
        cells.RowAbsolute1 = cells.RowAbsolute2 = cells.ColumnAbsolute1 = cells.ColumnAbsolute2 = true;
        return cells;
    }

    void Table(TableRefNode node)
    {
        var parts = node.Table != null && book.Tables[node.Table] is { } named ? (named, StructuredReference.Parse(node.Table, node.Specifier))
            : string.IsNullOrEmpty(node.Table) && sheet != null && book.Tables.At(sheet, row, column) is { } own ? (own, StructuredReference.Parse(null, node.Specifier)) : (null, null);
        if (parts is not ({ } table, { } specifier))
        {
            text.Append(CellError.Name.Text());
            return;
        }
        if (specifier.Area(table, row, out var area) is { } error)
        {
            text.Append(error == CellError.Reference ? "[.#REF!]" : error.Text());
            return;
        }
        text.Append('[');
        if (table.Sheet != sheet || forName)
            text.Append('$').Append(Quoted(table.Sheet.Name));
        // The formula's own row is the row it stands in, wherever it is copied to.
        var line = specifier.ThisRow ? "" : "$";
        text.Append(".$").Append(CellRef.ColumnName(area.Column)).Append(line).Append(Number(area.Row));
        if (!area.IsSingleCell)
            text.Append(":.$").Append(CellRef.ColumnName(area.LastColumn)).Append(line).Append(Number(area.LastRow));
        text.Append(']');
    }

    static string Number(int row) => (row + 1).ToString(CultureInfo.InvariantCulture);

    void Reference(RefNode reference)
    {
        var (first, last) = ("", "");
        if (reference.Sheet is { } prefix)
        {
            // In a name a reference to the sheet the name is used on names none.
            if (prefix.First == null && (prefix.Book != null || !forName))
            {
                unknown = true;
                return;
            }
            if (forRule && prefix.Book is null or "0" && (prefix.First != null && book.Sheet(prefix.First) == null || prefix.Last != null && book.Sheet(prefix.Last) == null))
            {
                text.Append("#REF!");
                return;
            }
            if (prefix.First != null)
                first = "$" + Quoted(prefix.First);
            if (prefix.Last != null)
                last = "$" + Quoted(prefix.Last);
            if (prefix.Book is not (null or "0"))
            {
                if (book.LinkAddress(prefix.Book) is not { Length: > 0 } address)
                {
                    unknown = true;
                    return;
                }
                // Excel takes a doubled apostrophe for two.
                first = "'" + address.Replace("'", "%27", StringComparison.Ordinal) + "'#" + first;
            }
        }
        text.Append('[').Append(first).Append('.');
        Corner(reference, true);
        if (reference.Kind != RefKind.Cell || last.Length > 0)
        {
            text.Append(':').Append(last).Append('.');
            Corner(reference, reference.Kind == RefKind.Cell);
        }
        text.Append(']');
    }

    void Corner(RefNode reference, bool first)
    {
        var (r, c, fixedRow, fixedColumn) = first ? (reference.Row1, reference.Column1, reference.RowAbsolute1, reference.ColumnAbsolute1)
            : (reference.Row2, reference.Column2, reference.RowAbsolute2, reference.ColumnAbsolute2);
        if (reference.Kind != RefKind.Rows)
        {
            if (fixedColumn)
                text.Append('$');
            text.Append(CellRef.ColumnName(RefNode.At(c, fixedColumn, column, Grid.Columns)));
        }
        if (reference.Kind != RefKind.Columns)
        {
            if (fixedRow)
                text.Append('$');
            text.Append(Number(RefNode.At(r, fixedRow, row, Grid.Rows)));
        }
    }

    /// <summary>The functions OpenFormula has names of its own for (measured).</summary>
    static readonly Dictionary<string, string> Renamed = new(StringComparer.Ordinal)
    {
        ["BETA.INV"] = "BETAINV", ["BINOM.DIST"] = "BINOMDIST", ["BINOM.INV"] = "CRITBINOM", ["CEILING.MATH"] = "CEILING", ["CHIDIST"] = "LEGACY.CHIDIST",
        ["CHIINV"] = "LEGACY.CHIINV", ["CHISQ.DIST"] = "CHISQDIST", ["CHISQ.DIST.RT"] = "LEGACY.CHIDIST", ["CHISQ.INV"] = "CHISQINV", ["CHISQ.INV.RT"] = "LEGACY.CHIINV",
        ["CHISQ.TEST"] = "LEGACY.CHITEST", ["CHITEST"] = "LEGACY.CHITEST", ["CONFIDENCE.NORM"] = "CONFIDENCE", ["COVARIANCE.P"] = "COVAR", ["DBCS"] = "JIS",
        ["ERFC.PRECISE"] = "ERFC", ["EXPON.DIST"] = "EXPONDIST", ["F.DIST"] = "FDIST", ["F.DIST.RT"] = "LEGACY.FDIST", ["F.INV"] = "FINV", ["F.INV.RT"] = "LEGACY.FINV",
        ["FDIST"] = "LEGACY.FDIST", ["FINV"] = "LEGACY.FINV", ["FLOOR.MATH"] = "FLOOR", ["FORECAST.LINEAR"] = "FORECAST", ["FORMULATEXT"] = "FORMULA", ["GAMMA.DIST"] = "GAMMADIST", ["GAMMA.INV"] = "GAMMAINV",
        ["GAMMALN.PRECISE"] = "GAMMALN", ["HYPGEOM.DIST"] = "HYPGEOMDIST", ["LOGNORM.DIST"] = "LOGNORMDIST", ["LOGNORM.INV"] = "LOGINV", ["MODE.SNGL"] = "MODE",
        ["NORM.DIST"] = "NORMDIST", ["NORM.INV"] = "NORMINV", ["NORM.S.INV"] = "LEGACY.NORMSINV", ["NORMSDIST"] = "LEGACY.NORMSDIST", ["NORMSINV"] = "LEGACY.NORMSINV",
        ["PERCENTILE.INC"] = "PERCENTILE", ["PERCENTRANK.INC"] = "PERCENTRANK", ["POISSON.DIST"] = "POISSON", ["QUARTILE.INC"] = "QUARTILE", ["RANK.EQ"] = "RANK",
        ["SKEW.P"] = "SKEWP", ["STDEV.P"] = "STDEVP", ["STDEV.S"] = "STDEV", ["T.INV.2T"] = "TINV", ["TDIST"] = "LEGACY.TDIST", ["VAR.P"] = "VARP", ["VAR.S"] = "VAR",
        ["WEIBULL.DIST"] = "WEIBULL", ["Z.TEST"] = "ZTEST",
    };

    /// <summary>The functions written as Microsoft's own (measured; the last four after the pattern of the others).</summary>
    static readonly HashSet<string> Microsofts = new(StringComparer.Ordinal)
    {
        "AGGREGATE", "ARRAYTOTEXT", "BAHTTEXT", "CEILING", "CEILING.PRECISE", "CHOOSECOLS", "CHOOSEROWS", "CONCAT", "CONFIDENCE.T", "COVARIANCE.S",
        "DATESTRING", "DROP", "ECMA.CEILING", "ENCODEURL", "ERF.PRECISE", "EXPAND", "F.TEST", "FIELDVALUE", "FILTER", "FILTERXML", "FLOOR", "FLOOR.PRECISE",
        "GROUPBY", "HSTACK", "HYPGEOMDIST", "IFS", "ISO.CEILING", "ISOMITTED", "ISTHAIDIGIT", "LET", "LOGNORMDIST", "MAXIFS", "MINIFS", "MODE.MULT",
        "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.S.DIST", "NUMBERSTRING", "PERCENTILE.EXC", "PERCENTOF", "PERCENTRANK.EXC", "PHONETIC", "PIVOTBY",
        "QUARTILE.EXC", "RANDARRAY", "RANK.AVG", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "SEQUENCE", "SINGLE", "SORT",
        "SORTBY", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.TEST", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT",
        "THAIDAYOFWEEK", "THAIDIGIT", "THAIMONTHOFYEAR", "THAINUMSOUND", "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "TOCOL", "TOROW", "UNIQUE",
        "USDOLLAR", "VALUETOTEXT", "VSTACK", "WORKDAY.INTL", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "ANCHORARRAY", "WEBSERVICE", "IMAGE", "STOCKHISTORY", "_FV",
    };
}
