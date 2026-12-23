namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// Formulas in the file's words (English, commas between arguments) from one way of naming cells into the other. The
/// parts of a formula hold a relative reference as its distance from the formula's cell, so that either notation is
/// a reading of the same parts.
/// </summary>
static class Notation
{
    /// <summary>
    /// A formula given for a cell as the file holds it. One given in A1 that names rows and columns by numbers, which
    /// A1 has no names for, is read by numbers as a whole, as Excel reads it (measured: Range.Formula = "=R1C1" is
    /// =$A$1, "=A1+R1C1" the name A1 and the cell; "=C1" and "=R:R" are the cell and the column of A1). So is one where
    /// LET or LAMBDA gives a name that is a cell's ("=LET(x1,1,x1+r1)" adds up the first row).
    /// </summary>
    /// <param name="defined">Whether the workbook has a name: a cell and a field behind it may be one (Q1.Sales).</param>
    /// <exception cref="FormatException">The formula names cells by numbers and cannot be read.</exception>
    public static string Read(string text, int row, int column, ReferenceStyle style, Func<string, bool>? defined = null)
    {
        if (style == ReferenceStyle.R1C1)
            return FromNumbers(text, row, column);
        // So may the name of a sheet that begins with a digit stand without quotes (Range.Formula = "=2024!A1").
        if (NamesNumberedSheet(text) && FormulaParser.TryParse(text, row, column) is { } sheets)
            text = (text.StartsWith('=') ? "=" : "") + FormulaWriter.Write(sheets, row, column);
        var given = text;
        // Two points between cells are the colon to Excel (Range.Formula = "=SUM(A1..B2)" is =SUM(A1:B2)), and one behind them
        // names a field ("=A1.Population"). Where only a reference may stand there is none: "=ROW(A1.Population)" is read by numbers.
        var misplaced = false;
        if (HasPoints(text) && FormulaParser.TryParse(text, row, column, Syntax.FileByPoints) is { } points)
        {
            if (defined != null)
                points = new ParsedFormula(new Defined(defined).Of(points.Root), points.Trailing);
            misplaced = TypedRules.MisplacesField(points.Root);
            if (!misplaced)
                text = (text.StartsWith('=') ? "=" : "") + FormulaWriter.Write(points, row, column);
        }
        if (!misplaced && (!MayNameNumbers(given) && !given.Contains("LET(", StringComparison.OrdinalIgnoreCase) && !given.Contains("LAMBDA(", StringComparison.OrdinalIgnoreCase)
            || FormulaParser.TryParse(text, row, column) is { CellsAreNames: false } parts && !TypedFormula.NamesNumbers(parts)))
            return text;
        return FormulaParser.TryParse(given, row, column, Syntax.FileByNumbers) is { } numbers && !TypedFormula.NamesNumbers(numbers) && !(misplaced && TypedRules.MisplacesField(numbers.Root))
            ? FormulaWriter.Write(numbers, row, column) : text;
    }

    /// <summary>A formula that names cells by numbers, as the file holds it for a cell.</summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    public static string FromNumbers(string text, int row, int column)
    {
        try
        {
            var parts = FormulaParser.Parse(text, row, column, Syntax.FileByNumbers);
            if (text.Contains('.') && TypedRules.MisplacesField(parts.Root))
                throw new FormulaException("A field is no reference.", 0);
            return FormulaWriter.Write(parts, row, column);
        }
        catch (FormulaException e)
        {
            throw new FormatException(e.Message, e);
        }
    }

    /// <summary>Whether a formula holds two points, or one that may stand between a value and its field: only then it is worth reading.</summary>
    static bool HasPoints(string text)
    {
        for (var point = text.IndexOf('.'); point >= 0 && point + 1 < text.Length; point = text.IndexOf('.', point + 1))
        {
            if (text[point + 1] is '.' or '[')
                return true;
            if (point == 0 || !char.IsLetterOrDigit(text[point + 1]))
                continue;
            if (text[point - 1] is ')' or ']' or '}' or '#' or '"' or ' ')
                return true;
            // A cell's number, a row's behind a colon or a column's letters before it, not a number's digits nor a function's name (STDEV.S).
            var from = point;
            while (from > 0 && char.IsAsciiDigit(text[from - 1]))
                from--;
            var digits = from < point;
            while (from > 0 && char.IsAsciiLetter(text[from - 1]))
                from--;
            if (from < point && (digits && !char.IsAsciiDigit(text[from]) || from > 0 && text[from - 1] is '$' or ':'))
                return true;
        }
        return false;
    }

    /// <summary>Cells and fields of theirs that together are a name somebody has defined (Q1.Sales) as that name.</summary>
    sealed class Defined(Func<string, bool> defined) : NodeRewriter
    {
        public Node Of(Node node) => Visit(node);

        protected override Node Reference(RefNode node) => node;

        protected override Node? Instead(Node node) => node is FunctionNode { Word: { } word } && defined(word) ? new NameNode(null, word) { Space = node.Space } : null;
    }

    /// <summary>Whether a word that begins with a digit stands before an exclamation mark.</summary>
    static bool NamesNumberedSheet(string text)
    {
        for (var mark = text.IndexOf('!'); mark > 0; mark = text.IndexOf('!', mark + 1))
        {
            var at = mark;
            while (at > 0 && (char.IsLetterOrDigit(text[at - 1]) || text[at - 1] is '_' or '.' or ':'))
                at--;
            if (at < mark && char.IsAsciiDigit(text[at]))
                return true;
        }
        return false;
    }

    /// <summary>Whether a formula in A1 holds a word that could be rows and columns by their numbers and is no cell: only then it is worth reading.</summary>
    static bool MayNameNumbers(string text)
    {
        for (var at = 0; at < text.Length;)
        {
            var c = text[at];
            if (c is '"' or '\'')
            {
                at = text.IndexOf(c, at + 1) is > 0 and var end ? end + 1 : text.Length;
                continue;
            }
            if (!char.IsLetter(c) && c is not ('_' or '\\'))
            {
                at++;
                continue;
            }
            var start = at;
            while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '.' or '\\' or '?'))
                at++;
            // Beside a dollar sign a word is a column.
            if ((c | 0x20) is 'r' or 'c' && !(start > 0 && text[start - 1] == '$') && !(at < text.Length && text[at] == '$')
                && text.AsSpan(start, at - start) is var word && !CellRef.TryParse(word, out _) && Culture.EnUS.ReadsByNumbers(word))
                return true;
        }
        return false;
    }

    /// <summary>
    /// A typed formula with the sheet it was typed on before the references that name none: how Excel keeps the formula
    /// of a name (measured: =$A$1 typed on Data is =Data!$A$1, =SUM(A1:A3) is =SUM(Data!A1:A3)).
    /// </summary>
    public static ParsedFormula On(Worksheet sheet, ParsedFormula formula)
    {
        var made = new OnSheet(new SheetPrefix(Culture.EnUS.SheetName(sheet.Name), null, sheet.Name, null)).Of(formula.Root);
        return ReferenceEquals(made, formula.Root) ? formula : new ParsedFormula(made, formula.Trailing);
    }

    sealed class OnSheet(SheetPrefix sheet) : NodeRewriter
    {
        public Node Of(Node node) => Visit(node);

        protected override Node Reference(RefNode node) => node.Sheet != null ? node : With(node, sheet, node.RowAbsolute1, node.ColumnAbsolute1, node.RowAbsolute2, node.ColumnAbsolute2, 0, 0);
    }

    /// <summary>A formula whose references all have rows and columns that stay or move as a choice says (Excel's ConvertFormula with ToAbsolute), counted from a cell.</summary>
    public static ParsedFormula Fixed(ParsedFormula formula, bool rows, bool columns, int row, int column)
    {
        var made = new Fixing(rows, columns, row, column).Of(formula.Root);
        return ReferenceEquals(made, formula.Root) ? formula : new ParsedFormula(made, formula.Trailing);
    }

    sealed class Fixing(bool rows, bool columns, int row, int column) : NodeRewriter
    {
        public Node Of(Node node) => Visit(node);

        protected override Node Reference(RefNode node) =>
            // The rows of whole columns stay what they are, and so do the columns of whole rows.
            With(node, node.Sheet, node.Kind == RefKind.Columns || rows, node.Kind == RefKind.Rows || columns, node.Kind == RefKind.Columns || rows, node.Kind == RefKind.Rows || columns, row, column);
    }

    /// <summary>A reference with another sheet, or with coordinates that stay or are counted from a cell where the others were not.</summary>
    static RefNode With(RefNode node, SheetPrefix? sheet, bool row1, bool column1, bool row2, bool column2, int row, int column)
    {
        return new RefNode
        {
            Sheet = sheet, Kind = node.Kind, Space = node.Space,
            Row1 = Line(node.Row1, node.RowAbsolute1, row1, row, Grid.Rows), RowAbsolute1 = row1,
            Column1 = Line(node.Column1, node.ColumnAbsolute1, column1, column, Grid.Columns), ColumnAbsolute1 = column1,
            Row2 = Line(node.Row2, node.RowAbsolute2, row2, row, Grid.Rows), RowAbsolute2 = row2,
            Column2 = Line(node.Column2, node.ColumnAbsolute2, column2, column, Grid.Columns), ColumnAbsolute2 = column2,
        };

        static int Line(int value, bool stays, bool toStay, int origin, int size) =>
            stays == toStay ? value : toStay ? RefNode.At(value, false, origin, size) : value - origin;
    }
}
