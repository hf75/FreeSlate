using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// The functions that take a list with a header row, a field and a range of criteria (DSUM and its like).
static partial class Functions
{
    enum Gather : byte
    {
        Sum,
        Average,
        Count,
        CountAll,
        Get,
        Most,
        Least,
        Product,
        Variance,
        VarianceAll,
        Deviation,
        DeviationAll,
    }

    static void RegisterDatabase()
    {
        // An error given for one of the three is the answer before anything else is looked at: the database's first, then
        // the field's, then the criteria's (measured: DSUM(A1,1/0,N4) is #DIV/0!, though neither A1 nor N4 would do;
        // DSUM(A1:D6,"zz",INDIRECT("x")) is #REF!, DSUM(INDIRECT("x"),1/0,N1:N2) too), so the functions take errors
        // themselves. An error in a cell given for the field is none of these but a name (see Records.Find).
        const FunctionFlags own = FunctionFlags.TakesErrors | FunctionFlags.TakesCells;
        Set("DAVERAGE", static (ref Args a) => Database(ref a, Gather.Average), own);
        Set("DCOUNT", static (ref Args a) => Database(ref a, Gather.Count), own);
        Set("DCOUNTA", static (ref Args a) => Database(ref a, Gather.CountAll), own);
        Set("DGET", static (ref Args a) => Database(ref a, Gather.Get), own);
        Set("DMAX", static (ref Args a) => Database(ref a, Gather.Most), own);
        Set("DMIN", static (ref Args a) => Database(ref a, Gather.Least), own);
        Set("DPRODUCT", static (ref Args a) => Database(ref a, Gather.Product), own);
        Set("DSTDEV", static (ref Args a) => Database(ref a, Gather.Deviation), own);
        Set("DSTDEVP", static (ref Args a) => Database(ref a, Gather.DeviationAll), own);
        Set("DSUM", static (ref Args a) => Database(ref a, Gather.Sum), own);
        Set("DVAR", static (ref Args a) => Database(ref a, Gather.Variance), own);
        Set("DVARP", static (ref Args a) => Database(ref a, Gather.VarianceAll), own);
    }

    /// <summary>
    /// What the field holds in the records the criteria take, gathered. The database and the criteria are ranges of one
    /// rectangle each, a row of names and at least one row below it (anything else is #VALUE!: a single cell, a header
    /// alone, a union, a range over several sheets, a value). The records end with the sheet's last row that holds
    /// something, however far the range goes (measured: DCOUNTA(A:B,,D:D) counts the rows down to the cell that asks).
    /// </summary>
    static Value Database(ref Args a, Gather how)
    {
        var e = a.E;
        var list = a[0];
        var field = a.Count > 1 ? a[1] : Value.Missing;
        var criteria = a.Count > 2 ? a[2] : Value.Missing;
        if (list.IsError)
            return list;
        if (field.IsError)
            return field;
        if (criteria.IsError)
            return criteria;
        if (!Rectangle(list) || !Rectangle(criteria))
            return Value.BadValue;
        if (field.IsReference && field.Reference.IsSingleCell)
        {
            field = e.Spreadable(field);
            if (field.IsError)
                field = Value.Of(e.Culture.ErrorText(field.Error));
        }
        var table = new Records(e, list.Reference);
        // DCOUNT and DCOUNTA without a field count the records themselves; the others need one.
        int column;
        if (field.IsMissing && how is Gather.Count or Gather.CountAll)
            column = -1;
        else if (table.Field(field) is { } found)
            column = found;
        else
            return Value.BadValue;
        var conditions = new Conditions(table, criteria.Reference);
        var (sheet, range) = (table.Sheet, table.Range);
        var last = Math.Min(range.LastRow, sheet.Cells.RowCount - 1);
        var calc = e.Calc;
        double sum = 0, product = 1, most = double.NegativeInfinity, least = double.PositiveInfinity;
        long count = 0;
        var numbers = how >= Gather.Variance ? new List<double>() : null;
        var single = Value.Empty;
        for (var row = range.Row + 1; row <= last; row++)
        {
            if (conditions.Takes(row, row - range.Row - 1) is not { } taken)
                return e.NotAvailable(conditions.Missing ?? "criteria");
            if (!taken)
                continue;
            if (column < 0)
            {
                count++;
                continue;
            }
            var value = calc.Read(sheet, row, range.Column + column);
            // By the rules of Lotus 1-2-3 a text is a zero to all that count or calculate.
            if (e.Lotus && how is not (Gather.CountAll or Gather.Get))
                value = Evaluator.Counted(value);
            switch (how)
            {
                case Gather.Count:
                    // Errors are not counted, nor are they the answer (measured).
                    if (value.IsNumber)
                        count++;
                    continue;
                case Gather.CountAll:
                    if (!value.IsEmpty)
                        count++;
                    continue;
                case Gather.Get:
                    // Only a record whose field holds something counts, an empty text too, and its value is the answer,
                    // an error too; a record that two rows of the criteria take counts once (measured).
                    if (value.IsEmpty)
                        continue;
                    if (++count > 1)
                        return Value.BadNumber;
                    single = value;
                    continue;
            }
            if (value.IsError)
                return value;
            if (!value.IsNumber)
                continue;
            var x = value.Number;
            count++;
            sum = Arithmetic.Add(sum, x);
            product = Arithmetic.Multiply(product, x);
            most = Math.Max(most, x);
            least = Math.Min(least, x);
            numbers?.Add(x);
        }
        // The sum, product and mean as the numbers come, each step rounded as Excel's operators round it, and nothing
        // settled at the end (measured to the last digit: DSUM over 0.1, 0.2 and -0.3 is 5.55E-17, where SUM gives 0).
        return how switch
        {
            Gather.Sum => Value.Of(sum),
            Gather.Average => count == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(sum, count)),
            Gather.Count or Gather.CountAll => (double)count,
            Gather.Get => count == 0 ? Value.BadValue : single,
            Gather.Most => count == 0 ? Value.Zero : Value.Of(most),
            Gather.Least => count == 0 ? Value.Zero : Value.Of(least),
            Gather.Product => count == 0 ? Value.Zero : Value.Of(product),
            Gather.Variance => Spread(numbers!, all: false, root: false),
            Gather.VarianceAll => Spread(numbers!, all: true, root: false),
            Gather.Deviation => Spread(numbers!, all: false, root: true),
            _ => Spread(numbers!, all: true, root: true),
        };
    }

    static bool Rectangle(in Value value) => value.IsReference && value.Reference.IsSimple && value.Reference.Range.Rows >= 2;

    /// <summary>
    /// The variance of numbers, or its square root: the squares of their distances from the mean, summed and divided by
    /// their count (all) or one less (a sample); none, or one for a sample, is #DIV/0!. Excel takes it from the sum of
    /// the squares and the square of the sum, unless the difference of the two is less than a hundredth of the sum of the
    /// squares, when the numbers lie so close together that it would have lost too many digits: then it sums the squares
    /// of the distances from the mean. Each step is rounded as Excel's operators round it (measured to the last digit with
    /// 170 sets of two to nine numbers, the edge between a share of 0.009999998 and one of 0.01000047).
    /// </summary>
    static Value Spread(List<double> numbers, bool all, bool root)
    {
        var n = numbers.Count;
        if (n == 0 || n == 1 && !all)
            return Value.DivisionByZero;
        double sum = 0, squares = 0;
        foreach (var x in numbers)
        {
            sum = Arithmetic.Add(sum, x);
            squares = Arithmetic.Add(squares, Arithmetic.Multiply(x, x));
        }
        var left = Arithmetic.Subtract(squares, Arithmetic.Divide(Arithmetic.Multiply(sum, sum), n));
        double variance;
        if (left < squares * 0.01)
        {
            var mean = Arithmetic.Divide(sum, n);
            double distances = 0;
            foreach (var x in numbers)
            {
                var distance = Arithmetic.Subtract(x, mean);
                distances = Arithmetic.Add(distances, Arithmetic.Multiply(distance, distance));
            }
            variance = Arithmetic.Divide(distances, all ? n : n - 1);
        }
        else if (all)
            variance = Arithmetic.Divide(Arithmetic.Subtract(Arithmetic.Multiply(n, squares), Arithmetic.Multiply(sum, sum)), (double)n * n);
        else
            variance = Arithmetic.Divide(left, n - 1);
        return Value.Of(root ? Math.Sqrt(variance) : variance);
    }

    /// <summary>
    /// A text in a row of names, or a value there as a text: a number as it is written in general, a logical value as its
    /// word, an error as it is shown (measured: DSUM(A1:C4,2,I1:I2) finds the field whose name is #N/A by a criterion of that
    /// name, and by the text "#NV" in German).
    /// </summary>
    static string? NameOf(Evaluator e, in Value value) => value.Kind switch
    {
        Kind.Text => value.Text,
        Kind.Empty => "",
        Kind.Number or Kind.Logical => Operators.ToText(value, e.Culture, out var text, out _) ? text : null,
        Kind.Error => e.Culture.ErrorText(value.Error),
        _ => null,
    };

    /// <summary>
    /// What a value in the criteria asks of a field. A text without a comparison in front that reads as no number, no
    /// logical value and no error asks for the texts that begin with it (measured: "ab" takes "abc" and "AB", not "xab"
    /// nor "Äb"; "" takes every text, the empty one too, but no empty cell; wildcards work, and "a~" asks for "a*" itself);
    /// everything else asks what it asks of COUNTIF ("1" takes the number 1 and the text " 1", not 15; "WAHR" takes TRUE).
    /// </summary>
    static Criterion Ask(in Value value, Evaluator e)
    {
        // By the rules of Lotus 1-2-3 a text asks for the texts that are the same as a whole; "" still takes every text.
        if (value.IsText && (e.Lotus ? value.Text.Length == 0 : Begins(value.Text, e.Calc)))
            return Criterion.Of(Value.Of("=" + value.Text + "*"), e.Calc);
        return Criterion.Of(value, e.Calc, e.Lotus);
    }

    /// <summary>Whether COUNTIF would read a text as a text to compare with: no sign in front, no number, no logical value, no error by its name.</summary>
    static bool Begins(string text, Calculator calc)
    {
        if (text.Length > 0 && text[0] is '=' or '<' or '>')
            return false;
        if (calc.TryNumber(text, out _))
            return false;
        var culture = calc.Culture;
        if (culture.IsTrue(text) || culture.IsFalse(text))
            return false;
        if (text.Length > 0 && text[0] == '#')
        {
            if (text.Equals("#CALC!", StringComparison.OrdinalIgnoreCase) || text.Equals("#PYTHON!", StringComparison.OrdinalIgnoreCase))
                return false;
            if (culture.TryParseError(text, out var error) && error is not (CellError.Calculation or CellError.Unknown))
                return false;
        }
        return true;
    }

    /// <summary>
    /// Whether a value stands for TRUE where a criterion is no field's: a number other than zero, TRUE, and the word for
    /// TRUE as a text in any case ("WAHR", "wahr", not " WAHR" nor "TRUE" in German); an error, an empty cell, another
    /// text are FALSE. Of several values the first counts (measured: =A2:B2 is the record's Id).
    /// </summary>
    static bool Truth(Evaluator e, Value value)
    {
        if (value.IsArray)
            value = value.Array.First;
        else if (value.IsReference)
            value = e.Calc.Read(value.Reference.Sheet, value.Reference.Range.Row, value.Reference.Range.Column);
        return value.Kind switch
        {
            Kind.Number or Kind.Logical => !Arithmetic.IsNothing(value.Number),
            Kind.Text => e.Culture.IsTrue(value.Text),
            _ => false,
        };
    }

    /// <summary>The database: its range, and the names of its fields as they are found.</summary>
    sealed class Records
    {
        public readonly Evaluator E;
        public readonly Worksheet Sheet;
        public readonly RangeRef Range;
        string?[]? names;

        public Records(Evaluator e, Reference reference)
        {
            (E, Sheet, Range) = (e, reference.Sheet, reference.Range);
            // Read through the calculation, which loads the sheet with its formulas marked; after that its rows are known.
            e.Calc.Read(Sheet, Range.Row, Range.Column);
        }

        /// <summary>
        /// The column a field names: a text by the name in the header row, in any case, as it is written (no wildcards,
        /// no blanks taken away; a number there is its general text, TRUE is "WAHR" in German); a number or a logical
        /// value as the column's number from 1, a fraction as the whole number below it (TRUE is the first, 2.9 the
        /// second); a cell with an error by the error's name, where the error itself is the answer (measured: DSUM(A1:C4,G1,M1:M2)
        /// with #N/A in G1 and as a name is the sum, DSUM(A1:C4,NA(),M1:M2) #N/A). An empty cell, a range and anything else
        /// name none (measured).
        /// </summary>
        public int? Field(in Value field)
        {
            switch (field.Kind)
            {
                case Kind.Number:
                case Kind.Logical:
                    var number = Arithmetic.Near(field.Number);
                    return number >= 1 && number <= Range.Columns ? (int)number - 1 : null;
                case Kind.Text:
                    return Find(field.Text);
                default:
                    return null;
            }
        }

        /// <summary>The first column whose name is a text, null where there is none.</summary>
        public int? Find(string name)
        {
            names ??= new string?[Range.Columns];
            for (var c = 0; c < Range.Columns; c++)
            {
                var known = names[c] ??= NameOf(E, E.Calc.Read(Sheet, Range.Row, Range.Column + c)) ?? "\0";
                if (known != "\0" && E.Culture.Same(known, name))
                    return c;
            }
            return null;
        }
    }

    /// <summary>One condition of a row of criteria: a criterion for a field's cell, or a formula.</summary>
    readonly struct Condition(int column, Criterion test, Computed? formula)
    {
        public readonly int Column = column;
        public readonly Criterion Test = test;
        public readonly Computed? Formula = formula;
    }

    /// <summary>
    /// The criteria: each row below the names a set of conditions that must all hold, a record taken where those of one
    /// row do. A cell under a field's name asks of that field what its value asks (see <see cref="Ask"/>); an empty one
    /// asks nothing, and a row that asks nothing takes every record, so do the empty rows of a range that goes beyond the
    /// sheet's last row (measured with N:N). Under a name that is no field's, an empty name too (even where the database
    /// has an empty name), a value holds for every record or for none (see <see cref="Truth"/>), and a formula is
    /// calculated for each record (see <see cref="Computed"/>). By the rules of Lotus 1-2-3 it is the other way round
    /// (measured): a formula is calculated for each record under a field's name, and what stands under another name asks nothing.
    /// </summary>
    sealed class Conditions
    {
        readonly Records table;
        readonly List<Condition[]> rows = [];
        readonly bool all;

        public string? Missing;

        public Conditions(Records table, Reference criteria)
        {
            this.table = table;
            var e = table.E;
            var calc = e.Calc;
            var (sheet, range) = (criteria.Sheet, criteria.Range);
            var fields = new int[range.Columns];
            for (var c = 0; c < range.Columns; c++)
            {
                var name = calc.Read(sheet, range.Row, range.Column + c);
                fields[c] = !name.IsEmpty && NameOf(e, name) is { } text && table.Find(text) is { } found ? found : -1;
            }
            var last = Math.Min(range.LastRow, sheet.Cells.RowCount - 1);
            if (last < range.LastRow)
            {
                all = true;
                return;
            }
            var row = new List<Condition>();
            for (var r = range.Row + 1; r <= last; r++)
            {
                row.Clear();
                var never = false;
                for (var c = 0; c < range.Columns && !never; c++)
                {
                    var column = range.Column + c;
                    if (e.Lotus && fields[c] < 0)
                        continue;
                    if (fields[c] >= 0 && !(e.Lotus && Formula(sheet, r, column) != null))
                    {
                        var value = calc.Read(sheet, r, column);
                        if (!value.IsEmpty)
                            row.Add(new Condition(fields[c], Ask(value, e), null));
                        continue;
                    }
                    if (Formula(sheet, r, column) is { } parts)
                    {
                        var kind = sheet.IsDynamicArray(r, column) ? FormulaKind.Dynamic : sheet.ArrayRange(r, column) != null ? FormulaKind.Array : FormulaKind.Plain;
                        row.Add(new Condition(-1, default, new Computed(table, sheet, r, column, parts, kind)));
                        continue;
                    }
                    var constant = calc.Read(sheet, r, column);
                    if (!constant.IsEmpty && !Truth(e, constant))
                        never = true;
                }
                if (never)
                    continue;
                if (row.Count == 0)
                {
                    all = true;
                    return;
                }
                rows.Add([.. row]);
            }
        }

        static ParsedFormula? Formula(Worksheet sheet, int row, int column)
        {
            ref readonly var cell = ref sheet.Cells.Find(row, column);
            return !Unsafe.IsNullRef(in cell) && cell.Formula is { } formula ? FormulaText.Parts(formula) : null;
        }

        /// <summary>Whether the criteria take a record, by its row and its place among the records; null where a formula cannot be calculated.</summary>
        public bool? Takes(int row, int record)
        {
            if (all)
                return true;
            var calc = table.E.Calc;
            foreach (var conditions in rows)
            {
                var met = true;
                foreach (var condition in conditions)
                {
                    if (condition.Formula is { } formula)
                    {
                        if (formula.Holds(record, out Missing) is not { } holds)
                            return null;
                        met = holds;
                    }
                    else
                        met = condition.Test.Matches(calc.Read(table.Sheet, row, table.Range.Column + condition.Column));
                    if (!met)
                        break;
                }
                if (met)
                    return true;
            }
            return false;
        }
    }

    /// <summary>
    /// A formula in the criteria under a name that is no field's. It is written for the first record and calculated for
    /// each record anew: its references with a relative row are moved down by the record's place and read from the
    /// database's sheet, wherever the criteria stand; such a reference that has no cell among the records (the names
    /// above them do not count) is #REF!. The other references are read as they are, and ROW() and COLUMN() are the
    /// criteria's cell itself (=ROW()=7 in H7 and =COLUMN()=8 take every record; =MOD(ROW(),3)=0 in N352 none, asked from
    /// row 53001). Measured with a database in A1:E21: =A2>100 takes the records whose Id is over 100, also from another
    /// sheet; =A2+0*Q1>100 takes none, =ISERROR(Q1) all, =A12>100 the first ten records (the eleventh would read A22),
    /// =ISREF(A2:F2) all; =$Q2=0 none but =Q$1=0 all; ERROR.TYPE(Q1) is 4. Beside a database in C20:E30, =ISREF(B19:C21)
    /// takes all records and =ISREF(C19:C20) all but the first.
    /// </summary>
    sealed class Computed
    {
        readonly Records table;
        readonly Worksheet sheet;
        readonly int row, column;
        readonly ParsedFormula formula;
        readonly FormulaKind kind;

        /// <summary>The database without its names.</summary>
        readonly RangeRef records;

        /// <summary>The references that move with the records, in the order they are written.</summary>
        readonly List<RefNode> moving = [];

        /// <summary>The database's sheet, where the formula stands on another.</summary>
        readonly SheetPrefix? home;

        /// <summary>The formula made ready for the records, by the references that are #REF! for them.</summary>
        readonly Dictionary<ulong, (ParsedFormula Formula, (RefNode Copy, RefNode Written)[] Moved)> variants = [];

        public Computed(Records table, Worksheet sheet, int row, int column, ParsedFormula formula, FormulaKind kind)
        {
            (this.table, this.sheet, this.row, this.column, this.formula, this.kind) = (table, sheet, row, column, formula, kind);
            var range = table.Range;
            records = new RangeRef(range.Row + 1, range.Column, range.LastRow, range.LastColumn);
            Collect(formula.Root);
            if (!ReferenceEquals(table.Sheet, sheet))
            {
                var name = table.Sheet.Name;
                home = new SheetPrefix("'" + name.Replace("'", "''") + "'", null, name, null);
            }
        }

        static bool Moves(RefNode reference) => reference.Kind != RefKind.Columns && (!reference.RowAbsolute1 || !reference.RowAbsolute2);

        void Collect(Node node)
        {
            switch (node)
            {
                case RefNode reference:
                    if (Moves(reference))
                        moving.Add(reference);
                    break;
                case BinaryNode:
                    // Down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.
                    var rights = new Stack<Node>();
                    for (; node is BinaryNode binary; node = binary.Left)
                        rights.Push(binary.Right);
                    Collect(node);
                    while (rights.TryPop(out var right))
                        Collect(right);
                    break;
                case UnaryNode unary:
                    Collect(unary.Operand);
                    break;
                case PostfixNode postfix:
                    Collect(postfix.Operand);
                    break;
                case ParenNode paren:
                    Collect(paren.Inner);
                    break;
                case FunctionNode function:
                    foreach (var argument in function.Arguments)
                        Collect(argument);
                    break;
                case CallNode call:
                    Collect(call.Target);
                    foreach (var argument in call.Arguments)
                        Collect(argument);
                    break;
            }
        }

        /// <summary>Whether the formula holds for a record by its place; null where it cannot be calculated, with what is missing.</summary>
        public bool? Holds(int record, out string? missing)
        {
            ulong outside = 0;
            for (var i = 0; i < moving.Count && i < 64; i++)
            {
                var cells = moving[i].Resolve(row + record, column);
                if (!cells.Intersects(records))
                    outside |= 1UL << i;
            }
            if (!variants.TryGetValue(outside, out var variant))
            {
                var moved = new List<(RefNode, RefNode)>();
                var index = 0;
                variant = (new ParsedFormula(Copy(formula.Root, outside, moved, ref index), formula.Trailing), [.. moved]);
                variants[outside] = variant;
            }
            foreach (var (copy, written) in variant.Moved)
            {
                var cells = written.Resolve(row + record, column);
                (copy.Row1, copy.Column1, copy.Row2, copy.Column2) = (cells.Row, cells.Column, cells.LastRow, cells.LastColumn);
            }
            var e = table.E;
            if (e.Calc.Evaluate(variant.Formula, sheet, row, column, kind, null, out missing) is not { } result)
                return null;
            return Truth(e, result);
        }

        /// <summary>The formula with its references fixed: those that move as the cells of the record (filled in for each), the others as they stand for the criteria's cell.</summary>
        Node Copy(Node node, ulong outside, List<(RefNode, RefNode)> moved, ref int index)
        {
            switch (node)
            {
                case RefNode reference:
                    {
                        if (Moves(reference))
                        {
                            var place = index++;
                            if (place < 64 && (outside & (1UL << place)) != 0)
                                return new ErrorNode(CellError.Reference, "#REF!") { Space = reference.Space };
                            var copy = Fixed(reference, home);
                            moved.Add((copy, reference));
                            return copy;
                        }
                        if (reference.RowAbsolute1 && reference.RowAbsolute2 && reference.ColumnAbsolute1 && reference.ColumnAbsolute2)
                            return reference;
                        var at = Fixed(reference, reference.Sheet);
                        var cells = reference.Resolve(row, column);
                        (at.Row1, at.Column1, at.Row2, at.Column2) = (cells.Row, cells.Column, cells.LastRow, cells.LastColumn);
                        return at;
                    }
                case BinaryNode:
                    {
                        var links = new Stack<BinaryNode>();
                        for (; node is BinaryNode link; node = link.Left)
                            links.Push(link);
                        var left = Copy(node, outside, moved, ref index);
                        while (links.TryPop(out var binary))
                        {
                            var right = Copy(binary.Right, outside, moved, ref index);
                            left = ReferenceEquals(left, binary.Left) && ReferenceEquals(right, binary.Right)
                                ? binary : new BinaryNode(binary.Op, left, right, binary.OpSpace) { Space = binary.Space };
                        }
                        return left;
                    }
                case UnaryNode unary:
                    {
                        var operand = Copy(unary.Operand, outside, moved, ref index);
                        return ReferenceEquals(operand, unary.Operand) ? unary : new UnaryNode(unary.Op, operand) { Space = unary.Space };
                    }
                case PostfixNode postfix:
                    {
                        var operand = Copy(postfix.Operand, outside, moved, ref index);
                        return ReferenceEquals(operand, postfix.Operand) ? postfix : new PostfixNode(operand, postfix.Op, postfix.OpSpace) { Space = postfix.Space };
                    }
                case ParenNode paren:
                    {
                        var inner = Copy(paren.Inner, outside, moved, ref index);
                        return ReferenceEquals(inner, paren.Inner) ? paren : new ParenNode(inner, paren.CloseSpace) { Space = paren.Space };
                    }
                case FunctionNode function:
                    {
                        var arguments = Copy(function.Arguments, outside, moved, ref index);
                        return arguments == null ? function
                            : new FunctionNode(function.Name, arguments, function.CloseSpace) { Space = function.Space, Gaps = function.Gaps, Bound = function.Bound };
                    }
                case CallNode call:
                    {
                        var target = Copy(call.Target, outside, moved, ref index);
                        var arguments = Copy(call.Arguments, outside, moved, ref index);
                        return ReferenceEquals(target, call.Target) && arguments == null ? call
                            : new CallNode(target, arguments ?? call.Arguments, call.CloseSpace) { Space = call.Space, Gaps = call.Gaps };
                    }
                default:
                    return node;
            }
        }

        /// <summary>The arguments copied, null where none changed.</summary>
        Node[]? Copy(Node[] arguments, ulong outside, List<(RefNode, RefNode)> moved, ref int index)
        {
            Node[]? copied = null;
            for (var i = 0; i < arguments.Length; i++)
            {
                var argument = Copy(arguments[i], outside, moved, ref index);
                if (!ReferenceEquals(argument, arguments[i]))
                    (copied ??= [.. arguments])[i] = argument;
            }
            return copied;
        }

        static RefNode Fixed(RefNode reference, SheetPrefix? sheet) => new()
        {
            Space = reference.Space,
            Sheet = sheet,
            Kind = reference.Kind,
            RowAbsolute1 = true,
            ColumnAbsolute1 = true,
            RowAbsolute2 = true,
            ColumnAbsolute2 = true,
        };
    }
}
