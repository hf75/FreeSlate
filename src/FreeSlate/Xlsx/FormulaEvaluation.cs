using System.Text;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

/// <summary>
/// A cell's formula worked out step by step, as Excel's "Evaluate Formula" shows it: the formula as it stands, the part
/// that is worked out next, and after each step the formula with the part's value in its place, until the result is
/// left. <see cref="Worksheet.EvaluateSteps(string)"/> begins one; nothing in the workbook changes by it.
/// <code>
/// var steps = sheet.EvaluateSteps("C1");          // =IF(A1+B1>5,A1*2,0)
/// while (!steps.IsDone)
/// {
///     Console.WriteLine($"{steps.Text}   {steps.Part}");
///     steps.Evaluate();
/// }
/// </code>
/// Excel tells its steps nobody but the user who looks at its dialog. The order here is that of the calculation: the
/// operands from left to right, then what is done with them, of IF, IFS, CHOOSE, SWITCH and IFERROR only the arguments
/// they come to; a range a function takes as a range stays a range, where one value is asked for the cell's value
/// stands in its place, several values stand there as an array constant.
/// </summary>
public sealed class FormulaEvaluation
{
    /// <summary>The longest text a value is shown with: an array of a whole column is not written out to its end.</summary>
    const int LongestValue = 1000;

    /// <summary>
    /// A part with what is put in its place; the cells the value is read from; whether what is put there is not yet the
    /// part's value, for it names cells or is one of several values to choose from (Early); and whether the at sign
    /// before the part, which chooses among them, stays for the next step (Signed).
    /// </summary>
    readonly record struct Step(Node Part, string Value, SheetRange? Cells, bool Early = false, bool Signed = false);

    readonly ParsedFormula? formula;
    readonly HashSet<Node>? cuts;
    readonly Culture culture;
    readonly bool byNumbers;
    readonly List<Step> steps = [];
    readonly Dictionary<Node, string> done = new(ReferenceEqualityComparer.Instance);
    readonly string result;
    readonly CellRef first;
    int at = -1;

    internal FormulaEvaluation(Worksheet sheet, int row, int column)
    {
        (Sheet, Cell) = (sheet, new CellRef(row, column));
        var book = sheet.Workbook;
        (culture, byNumbers) = (book.Culture, book.ReferenceStyle == ReferenceStyle.R1C1);
        Value = sheet[row, column];
        result = Shown(Calc.Value.From(Value));
        Text = Formula = result;
        if (sheet.Calculated(row, column) is not var (parts, place, kind, range))
        {
            at = 0;
            return;
        }
        (first, Entered, Filled) = (place, kind, range);
        if (book.Tables.At(sheet, first.Row, first.Column) is { } own)
            parts = new OwnTableNames(own.Name).Of(parts);
        formula = parts;
        cuts = kind == FormulaKind.Plain ? book.Calculator.Cuts(parts, sheet, first.Row, first.Column) : null;
        var worked = new List<Evaluator.Worked>();
        try
        {
            Computed = book.Calculator.Evaluate(parts, sheet, first.Row, first.Column, kind, range, out _, worked);
        }
        catch (Exception fault) when (fault is not OutOfMemoryException)
        {
            // A fault of the engine's own: the cell keeps its value, as it does in the calculation of the workbook.
        }
        // What the engine cannot calculate keeps the value of the file, to which the last step comes then.
        if (Computed is { } computed)
        {
            Value = (computed.IsArray ? Evaluator.Finish(computed.Array.Spread(row - first.Row, column - first.Column)) : computed).ToCell();
            result = Shown(computed);
        }
        Learn(worked);
        // The last step is the whole formula's.
        var last = steps.FindLastIndex(s => ReferenceEquals(s.Part, parts.Root) && !s.Early);
        var cells = last < 0 ? null : steps[last].Cells;
        if (last >= 0)
            steps.RemoveAt(last);
        steps.Add(new Step(parts.Root, result, cells));
        Next();
        Formula = Text;
    }

    /// <summary>What the calculation the steps were taken from came to, how the formula was entered, for which range and in which cell it stands: for checks.</summary>
    internal Value? Computed { get; }

    internal FormulaKind Entered { get; }

    internal RangeRef? Filled { get; }

    internal CellRef Place => first;

    public Worksheet Sheet { get; }

    public CellRef Cell { get; }

    /// <summary>The formula as the cell shows it, before the first step; of a cell without one its value.</summary>
    public string Formula { get; }

    /// <summary>The cell's value: what the last step comes to, of an array the cell's own.</summary>
    public CellValue Value { get; }

    /// <summary>
    /// The formula as it stands, with the equals sign in front, in the workbook's language and way to name cells
    /// ("=WENN(8>5;A1*2;0)"); at the end the result alone ("6", "\"abc\"", "{1;2;3}"), which it is at once for a cell
    /// without a formula.
    /// </summary>
    public string Text { get; private set; }

    /// <summary>Where the part worked out next begins in the text.</summary>
    public int Start { get; private set; }

    /// <summary>How long the part worked out next is; 0 at the end.</summary>
    public int Length { get; private set; }

    /// <summary>The part worked out next, as it stands in the text.</summary>
    public string Part => Text.Substring(Start, Length);

    /// <summary>The cells whose values the part comes to, where it names cells (A1, a name, what OFFSET gave); null for a calculation.</summary>
    public SheetRange? Cells => IsDone ? null : steps[at].Cells;

    /// <summary>What the part comes to, as the text will have it; empty at the end.</summary>
    public string PartValue => IsDone ? "" : steps[at].Value;

    /// <summary>Whether the result is all that is left.</summary>
    public bool IsDone => at >= steps.Count;

    /// <summary>Works the next part out and puts its value into the text; false where the result was there already.</summary>
    public bool Evaluate()
    {
        if (IsDone)
            return false;
        Done(steps[at]);
        Next();
        return true;
    }

    /// <summary>
    /// Goes into the cell the part worked out next names: its formula step by step, or its value where it has none
    /// (Excel's "Step In"; back outside, <see cref="Evaluate"/> puts that value in the cell's place). Null where the part
    /// names no single cell, and for a cell of another workbook, into which Excel does not go either.
    /// </summary>
    public FormulaEvaluation? StepIn() =>
        Cells is { Range.IsSingleCell: true } cells && cells.Sheet.Workbook == Sheet.Workbook ? cells.Sheet.EvaluateSteps(cells.Range.Row, cells.Range.Column) : null;

    public override string ToString() => Text;

    void Done(in Step step) => done[step.Part] = step.Signed ? "@" + step.Value : step.Value;

    /// <summary>On to the next step that changes the text.</summary>
    void Next()
    {
        while (++at < steps.Count)
        {
            var step = steps[at];
            var last = at == steps.Count - 1;
            var before = Write(default);
            // A character the text has nowhere shows where the part stands.
            var mark = '\uE000';
            while (before.Contains(mark))
                mark++;
            var marked = Write(step, mark);
            var start = marked.IndexOf(mark);
            // A part of what stands no longer in the text: of an argument that was given its value as a whole.
            if (start < 0)
                continue;
            var length = before.Length - marked.Length + 1;
            // A number with its sign is its own value, and so is what is a constant from the start.
            if (!last && before.AsSpan(start, length).SequenceEqual(step.Value))
            {
                Done(step);
                continue;
            }
            // A formula that is a constant, or was brought down to one, has come to its end.
            if (last && before.AsSpan(1).SequenceEqual(step.Value))
                continue;
            (Text, Start, Length) = (before, start, length);
            return;
        }
        (Text, Start, Length) = (result, 0, 0);
    }

    /// <summary>The formula with the values of the parts done in their places, and a mark in that of one part.</summary>
    string Write(in Step marked, char mark = default)
    {
        var filling = new Filling(Sheet.Workbook, done, marked, mark, cuts);
        var filled = filling.Of(formula!);
        return "=" + FormulaWriter.Show(filled, first.Row, first.Column, culture, filling.Cuts, byNumbers);
    }

    sealed class Filling(Workbook book, Dictionary<Node, string> values, Step marked, char mark, HashSet<Node>? cuts) : NodeRewriter
    {
        /// <summary>The parts an at sign stands before, those written anew among them.</summary>
        public readonly HashSet<Node>? Cuts = cuts is { Count: > 0 } ? new(cuts, ReferenceEqualityComparer.Instance) : null;

        protected override void Changed(Node was, Node now)
        {
            if (Cuts != null && Cuts.Contains(was))
                Cuts.Add(now);
        }

        public ParsedFormula Of(ParsedFormula formula) => new(Visit(formula.Root), formula.Trailing);

        // What is of another workbook stands there with that one's path, as everywhere a formula is shown.
        protected override Node Reference(RefNode node) => node.Sheet?.Book != null ? Linked(node) : node;

        protected override Node Named(NameNode node) => node.Sheet?.Book != null ? Linked(node) : node;

        protected override Node Table(TableRefNode table) => table.Table?.Contains('!') == true ? Linked(table) : table;

        Node Linked(Node node) => book.WithPaths(new ParsedFormula(node, "")).Root;

        protected override Node? Instead(Node node) =>
            ReferenceEquals(node, marked.Part) ? new ShownNode(marked.Signed ? "@" + mark : mark.ToString()) { Space = node.Space }
            : values.TryGetValue(node, out var value) ? new ShownNode(value) { Space = node.Space } : null;
    }

    static Node Bare(Node node)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        return node;
    }

    /// <summary>The steps of what the calculation worked out, in its order.</summary>
    void Learn(List<Evaluator.Worked> worked)
    {
        // A value in parentheses stands for the parentheses too: (5+3)*2 is 8*2.
        var parentheses = new Dictionary<Node, Node>(ReferenceEqualityComparer.Instance);
        Enclose(formula!.Root, parentheses);
        var seen = new HashSet<Node>(ReferenceEqualityComparer.Instance);
        for (var i = 0; i < worked.Count; i++)
        {
            var (part, value, cells) = worked[i];
            if (value.Kind is Kind.Missing or Kind.Lambda || part is ParenNode or MissingNode or NumberNode or TextNode or LogicalNode or ErrorNode or ArrayNode)
                continue;
            // Before one of several values is taken, all stand behind the at sign: @SEQUENCE(3) is @{1;2;3}, then 1.
            var signed = cuts != null && (cuts.Contains(part) || parentheses.TryGetValue(part, out var outer) && cuts.Contains(outer));
            if (value.IsReference)
            {
                // Cells named by their place, by a name or as a table's part are shown so already; what a function or an
                // operator comes to is shown as cells, and then as their values where these are asked for.
                if (part is RefNode or NameNode or TableRefNode or BinaryNode { Op: BinaryOp.Union } || Evaluator.IsSpill(part) || value.Reference.LastSheet != null || Chosen(part, worked, i) != null)
                    continue;
                steps.Add(new Step(parentheses.GetValueOrDefault(part, part), Shown(value), null, Early: true, signed));
                continue;
            }
            if (signed && value.IsArray && cells == null && !seen.Contains(part) && worked.FindIndex(i + 1, w => ReferenceEquals(w.Part, part)) is > 0 and var later && !worked[later].Value.IsArray)
            {
                steps.Add(new Step(parentheses.GetValueOrDefault(part, part), Shown(value), null, Early: true, Signed: true));
                continue;
            }
            // The cells IF and its like give come to their value where they are written, as the value of any other cell does.
            var given = part;
            var inner = new List<Node>();
            while (cells != null && Chosen(given, worked, i) is { } chosen)
                inner.Add(given = chosen);
            for (var k = inner.Count - 1; k >= 0; k--)
                Add(inner[k], Shown(value), k == inner.Count - 1 && inner[k] is not FunctionNode ? Named(cells!) : null);
            Add(part, Shown(value), cells != null && inner.Count == 0 ? Named(cells) : null);
        }

        void Add(Node part, string value, SheetRange? cells)
        {
            // What is calculated more than once (an argument of IFS for arrays) is shown the first time.
            if (seen.Add(part))
                steps.Add(new Step(parentheses.GetValueOrDefault(part, part), value, cells));
        }
    }

    /// <summary>The argument IF, CHOOSE or their like gave back as the cells it names; null for any other part.</summary>
    static Node? Chosen(Node part, List<Evaluator.Worked> worked, int before)
    {
        if (part is not FunctionNode function || Functions.Plain(function.Name).ToUpperInvariant() is not ("IF" or "IFS" or "CHOOSE" or "SWITCH" or "IFERROR" or "IFNA" or "LET"))
            return null;
        Reference? given = null;
        for (var i = before; i >= 0; i--)
        {
            if (ReferenceEquals(worked[i].Part, part) && worked[i].Value.IsReference)
                given ??= worked[i].Value.Reference;
            else if (given != null && worked[i].Value is { IsReference: true } value && ReferenceEquals(value.Reference, given) && Array.Exists(function.Arguments, a => ReferenceEquals(Bare(a), worked[i].Part)))
                return worked[i].Part;
        }
        return null;
    }

    static void Enclose(Node node, Dictionary<Node, Node> parentheses)
    {
        var open = new Stack<Node>();
        open.Push(node);
        while (open.TryPop(out var part))
        {
            switch (part)
            {
                case ParenNode paren:
                    var inner = Bare(paren);
                    parentheses[inner] = paren;
                    open.Push(inner);
                    break;
                case BinaryNode binary:
                    open.Push(binary.Left);
                    open.Push(binary.Right);
                    break;
                case UnaryNode unary:
                    open.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    open.Push(postfix.Operand);
                    break;
                case FunctionNode function:
                    Array.ForEach(function.Arguments, open.Push);
                    break;
                case CallNode call:
                    open.Push(call.Target);
                    Array.ForEach(call.Arguments, open.Push);
                    break;
            }
        }
    }

    SheetRange? Named(Reference cells) => cells.IsSimple ? new SheetRange(cells.Sheet, cells.Range) : null;

    /// <summary>A value as it stands in a formula: a text between quotes, several values as an array constant, cells by their address, nothing as 0.</summary>
    string Shown(in Value value)
    {
        switch (value.Kind)
        {
            case Kind.Number:
                return FormulaWriter.Number(value.Number, culture);
            case Kind.Text:
                return "\"" + value.Text.Replace("\"", "\"\"") + "\"";
            case Kind.Logical:
                return culture.Logical(value.Logical);
            case Kind.Error:
                return culture.ErrorText(value.Error);
            // An entity, a picture or a link by what its cell shows (not measured).
            case Kind.Rich:
                return RichShown.Text(value.Rich!, culture, Sheet.Workbook.Date1904);
            case Kind.Array:
                return Shown(value.Array);
            case Kind.Reference:
                var text = new StringBuilder();
                for (var area = value.Reference; area != null; area = area.Next)
                {
                    if (text.Length > 0)
                        text.Append(culture.ListSeparator);
                    if (area.Sheet.Workbook != Sheet.Workbook)
                    {
                        text.Append(Linked(area.Sheet, area.Range));
                        continue;
                    }
                    if (area.Sheet != Sheet)
                        text.Append(culture.SheetName(area.Sheet.Name, byNumbers)).Append('!');
                    text.Append(area.Range.Address(style: byNumbers ? ReferenceStyle.R1C1 : ReferenceStyle.A1, culture: culture));
                }
                return text.ToString();
            default:
                return "0";
        }
    }

    /// <summary>Cells of another workbook, whose path stands before the sheet's name.</summary>
    string Linked(Worksheet sheet, RangeRef range)
    {
        var book = Sheet.Workbook;
        var number = 1 + book.Links.Books.FindIndex(b => Enumerable.Range(0, b.Sheets.Count).Any(i => b.Held(i) == sheet));
        var cells = FormulaParser.Parse(LinkRewriter.Prefix(FormulaWriter.Number(number, Culture.EnUS), sheet.Name, null).Text + "!" + range.Address(), 0, 0);
        return FormulaWriter.Show(book.WithPaths(cells), 0, 0, culture, null, byNumbers);
    }

    string Shown(ArrayValue array)
    {
        var text = new StringBuilder("{");
        for (var r = 0; r < array.Rows; r++)
        {
            if (r > 0)
                text.Append(culture.ArrayRowSeparator);
            for (var c = 0; c < array.Columns; c++)
            {
                if (c > 0)
                    text.Append(culture.ArrayColumnSeparator);
                if (text.Length > LongestValue)
                    return text.Append("…}").ToString();
                var item = array[r, c];
                if (item.IsReference && item.Reference.IsSingleCell)
                    item = Calc.Value.From(item.Reference.Sheet[item.Reference.Range.Row, item.Reference.Range.Column]);
                text.Append(Shown(item));
            }
        }
        return text.Append('}').ToString();
    }
}
