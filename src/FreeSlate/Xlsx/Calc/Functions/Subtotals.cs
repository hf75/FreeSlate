using System.Runtime.CompilerServices;
using System.Xml;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// SUBTOTAL and AGGREGATE: the functions that choose a calculation by number and pass over hidden rows.
static partial class Functions
{
    static void RegisterSubtotals()
    {
        Set("SUBTOTAL", Subtotal);
        Set("AGGREGATE", Aggregate);
        SetForm("AGGREGATE", AggregateArguments);
    }

    /// <summary>
    /// AGGREGATE's arguments brought into the form their classes ask for, as for any function, but a cell written as
    /// the fourth argument stays the reference it is, as a range of several cells does: for the first thirteen
    /// calculations it is one of the ranges, whose row and formula count (measured: AGGREGATE(9,0,A1:A3,M4) passes
    /// over the subtotal in M4, AGGREGATE(9,6,A1:A3,C3) over the error in C3, and AGGREGATE(9,6,A1:A3,5) is #VALUE!);
    /// as the k of the others, an error value in the cell is #VALUE! (measured: AGGREGATE(14,6,A1:A10,C3)). Where an
    /// argument other than the data comes as an array, the function is calculated for each of its values.
    /// </summary>
    /// <summary>
    /// The class an argument of AGGREGATE is taken in, as written. A function giving a reference as the data is
    /// calculated the way AGGREGATE itself is, as what INDEX looks into (measured: AGGREGATE(9,0,OFFSET(A1,{0;4},0,4,1))
    /// adds A1:A4 in a formula of the older kind, Excel writing OFFSET(A1,@{0;4},0,4,1); inside SUM or SUMPRODUCT the
    /// offsets stay and the result is #VALUE!; as an array formula for E2:E3 it adds A1:A4 in E2 and A5:A8 in E3,
    /// inside SUM #VALUE! in both).
    /// </summary>
    internal static char AggregateClass(int index, char cls, Node written) =>
        index == 3 && Unwrapped(written) is RefNode or TableRefNode ? 'F' : index == 2 && cls == 'A' ? 'a' : cls;

    static Value AggregateArguments(Evaluator e, FunctionNode node, State state, bool single)
    {
        var function = (Function)node.Bound!;
        var written = node.Arguments;
        var rootSlot = e.IsRoot(node);
        var arguments = new Value[written.Length];
        var lift = false;
        for (var i = 0; i < written.Length; i++)
        {
            var cls = AggregateClass(i, function.Class(i), written[i]);
            arguments[i] = e.Operand(written[i], cls, state, rootSlot);
            lift |= i != 2 && arguments[i].IsArray;
        }
        e.Here = state;
        if (!lift)
            return e.Invoke(function, arguments);
        // The data is the same for every value; the others are taken place by place, a reference among the
        // numbers being no number.
        var operands = new Value[arguments.Length - 1];
        for (int i = 0, j = 0; i < arguments.Length; i++)
        {
            if (i != 2)
                operands[j++] = arguments[i];
        }
        var lifted = (Function: function, Arguments: arguments, Items: new Value[arguments.Length]);
        return e.Broadcast(operands, ref lifted, static (Evaluator ev, ref (Function Function, Value[] Arguments, Value[] Items) l, ReadOnlySpan<Value> items) =>
        {
            for (int i = 0, j = 0; i < l.Items.Length; i++)
            {
                if (i == 2)
                {
                    l.Items[i] = l.Arguments[2];
                    continue;
                }
                var item = items[j++];
                l.Items[i] = i < 2 && item.IsReference ? Value.BadValue : item;
            }
            return ev.Invoke(l.Function, l.Items);
        });
    }

    static Node Unwrapped(Node node)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        return node;
    }

    /// <summary>What SUBTOTAL and AGGREGATE pass over in their ranges.</summary>
    [Flags]
    enum Passing : byte
    {
        Nothing = 0,

        /// <summary>The rows that are hidden, by a hand or by a filter.</summary>
        Hidden = 1,

        /// <summary>The error values in the cells and arrays.</summary>
        Errors = 2,

        /// <summary>The cells whose formula has SUBTOTAL or AGGREGATE in it, and the cells such a formula fills.</summary>
        Subtotals = 4,

        /// <summary>The hidden rows a filter hid (see <see cref="Filtered"/>).</summary>
        Filtered = 8,
    }

    /// <summary>What SUBTOTAL and AGGREGATE gather of their data: the numbers in their order, how many values there are, and the first error.</summary>
    struct Gathered
    {
        public List<double> Numbers;
        public long Values;
        public Value Failure;

        /// <summary>Texts and logical values are numbers too (see <see cref="Worksheet.LotusEvaluation"/>).</summary>
        public bool Texts;

        public void Take(in Value value, Passing passing)
        {
            switch (value.Kind)
            {
                case Kind.Number:
                case Kind.Logical when Texts:
                    Numbers.Add(value.Number);
                    break;
                case Kind.Text when Texts:
                    Numbers.Add(0);
                    break;
                case Kind.Error:
                    if ((passing & Passing.Errors) != 0)
                        return;
                    if (Failure.Kind != Kind.Error)
                        Failure = value;
                    break;
                case Kind.Empty:
                case Kind.Missing:
                    return;
            }
            Values++;
        }
    }

    /// <summary>
    /// SUBTOTAL: one of eleven calculations over the cells of references, chosen by number (1 AVERAGE, 2 COUNT,
    /// 3 COUNTA, 4 MAX, 5 MIN, 6 PRODUCT, 7 STDEV, 8 STDEVP, 9 SUM, 10 VAR, 11 VARP), read as the older functions read
    /// whole numbers (measured: 8.9999999 is 9, 9.9 is 9). The cells of other subtotals are passed over, so subtotals
    /// can stand among the numbers they total, and so are the rows a filter hid; 101 to 111 pass over all hidden rows
    /// (not hidden columns).
    /// Only references are taken: Excel does not accept anything else written there, and a value that comes from a
    /// function is #VALUE!, a reference to several sheets too. An error value given is the result, before a number of
    /// none of the calculations (measured: SUBTOTAL(20,INDIRECT("Q")) is #REF!); an error in a cell after it.
    /// </summary>
    static Value Subtotal(ref Args a)
    {
        var number = a.Near(0);
        for (var i = 1; i < a.Count; i++)
        {
            if (a[i].Kind == Kind.Error)
                a.Number(i);
        }
        if (a.Failed)
            return a.Failure;
        var calculation = number is >= 101 and <= 111 ? number - 100 : number is >= 1 and <= 11 ? number : 0;
        if (calculation == 0)
            return Value.BadValue;
        for (var i = 1; i < a.Count; i++)
        {
            if (!a[i].IsReference || OnSheets(a[i].Reference))
                return Value.BadValue;
        }
        var passing = Passing.Subtotals | (number > 100 ? Passing.Hidden : Passing.Filtered);
        var gathered = new Gathered { Numbers = [], Texts = LotusCounts(a.E, calculation) };
        for (var i = 1; i < a.Count; i++)
            Walk(a.E, a[i].Reference, passing, ref gathered);
        return Summary(calculation, ref gathered);
    }

    /// <summary>
    /// AGGREGATE: one of nineteen calculations, chosen by number, and what it passes over, chosen by a second number
    /// (0 to 3 the cells of other subtotals, 4 to 7 nothing of that; 1, 3, 5 and 7 the hidden rows; 2, 3, 6 and 7 the
    /// error values; the others count the rows a filter hid as well, measured: AGGREGATE(9,4,A2:A9) sums them). Both
    /// are read as the older functions read whole numbers. The first thirteen are those of
    /// SUBTOTAL and MEDIAN and MODE.SNGL, over references only; 14 to 19 (LARGE, SMALL, PERCENTILE.INC,
    /// QUARTILE.INC, PERCENTILE.EXC, QUARTILE.EXC) take one range or array and the k or share after it.
    /// Measured, in this order: the numbers are read, then an error value written as the data, then the k, then
    /// whether the numbers are any of those there are (#VALUE!), then whether the data is what the calculation takes
    /// (#VALUE!), then the errors among the data, last whether the k fits the numbers (#NUM!).
    /// </summary>
    static Value Aggregate(ref Args a)
    {
        var calculation = a.Near(0);
        var option = a.Near(1);
        var form = calculation is >= 14 and <= 19;
        for (var i = 2; i < a.Count; i++)
        {
            if (a[i].Kind == Kind.Error)
                a.Number(i);
        }
        double k = 0;
        if (form && a.Count > 3)
            k = Place(ref a);
        if (a.Failed)
            return a.Failure;
        if (calculation is < 1 or > 19 || option is < 0 or > 7 || form && a.Count != 4)
            return Value.BadValue;
        var passing = (option < 4 ? Passing.Subtotals : Passing.Nothing)
                      | ((option & 1) != 0 ? Passing.Hidden : Passing.Nothing)
                      | (option is 2 or 3 or 6 or 7 ? Passing.Errors : Passing.Nothing);
        var gathered = new Gathered { Numbers = [], Texts = LotusCounts(a.E, calculation) };
        if (form)
        {
            ref readonly var data = ref a[2];
            if (data.IsReference && OnSheets(data.Reference))
                return Refused(ref a, 2);
            switch (data.Kind)
            {
                case Kind.Reference:
                    Walk(a.E, data.Reference, passing, ref gathered);
                    break;
                case Kind.Array:
                    // Of an array the numbers, and the errors where they are not passed over; texts and logical values are none.
                    var array = data.Array;
                    for (long i = 0; i < array.Count; i++)
                    {
                        var item = array.At(i);
                        if (item.IsNumber || item.IsError)
                            gathered.Take(item, passing);
                        else if (item.IsReference)
                            gathered.Take(Value.BadValue, passing);
                    }
                    break;
                case Kind.Number:
                    // A number written as the data is one; a text or a logical value written there is none (measured: AGGREGATE(16,6,"5",0.3) is #NUM!).
                    gathered.Numbers.Add(data.Number);
                    break;
            }
            if (gathered.Failure.Kind == Kind.Error)
                return gathered.Failure;
            var numbers = gathered.Numbers;
            numbers.Sort();
            switch (calculation)
            {
                case 14:
                case 15:
                    // LARGE and SMALL: a fraction of a place counts up for LARGE and down for SMALL.
                    if (!(k >= 1 && k <= numbers.Count))
                        return Value.BadNumber;
                    var place = (int)(calculation == 14 ? Math.Ceiling(k) : Math.Floor(k));
                    return numbers[calculation == 14 ? numbers.Count - place : place - 1];
                default:
                    return AtShare(numbers, k, exclusive: calculation >= 18, quartile: calculation is 17 or 19);
            }
        }
        for (var i = 2; i < a.Count; i++)
        {
            ref readonly var data = ref a[i];
            if (!data.IsReference || OnSheets(data.Reference))
                return Refused(ref a, i);
        }
        for (var i = 2; i < a.Count; i++)
        {
            ref readonly var data = ref a[i];
            // MODE.SNGL takes no range of several rectangles: #VALUE!, an error it may pass over (measured: AGGREGATE(13,6,(A1:A3,A5:A6)) is #N/A).
            if (calculation == 13 && data.Reference.Next != null)
                gathered.Take(Value.BadValue, passing);
            else
                Walk(a.E, data.Reference, passing, ref gathered);
        }
        return Summary(calculation, ref gathered);
    }

    /// <summary>
    /// AGGREGATE's k as its own argument gives it: a number, a logical value or a text that reads as one, in a cell
    /// too. A range of several cells is cut to the one in the formula's row or column in a formula of the older kind
    /// and to its first cell in an array formula, and is #VALUE! in a formula of today's Excel (measured:
    /// AGGREGATE(14,6,A1:A10,A1:A2)). An error value in the cell is #VALUE! as well.
    /// </summary>
    static double Place(ref Args a)
    {
        ref readonly var given = ref a[3];
        if (!given.IsReference)
            return a.Number(3);
        var reference = given.Reference;
        var cell = reference.IsSingleCell ? a.E.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column) : a.E.Mode switch
        {
            FormulaKind.Plain => a.E.Intersect(reference),
            FormulaKind.Array when reference.IsSimple => a.E.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column),
            _ => Value.BadValue,
        };
        if (!cell.IsError && a.E.ToNumber(cell, out var k, out _))
            return k;
        // #VALUE! in each case. No argument after this one can fail before it: the first failure noted stays.
        a.Fail(Value.BadValue);
        return 0;
    }

    /// <summary>
    /// #VALUE! for data AGGREGATE does not take, noted as the failure of that argument where the argument reads as no
    /// number (a reference to several sheets does): an error value written after it does not come first then
    /// (measured: AGGREGATE(14,6,One:Two!A1:A3,1/0) is #VALUE!).
    /// </summary>
    static Value Refused(ref Args a, int index)
    {
        if (a[index].IsReference)
            a.Number(index);
        return a.Failed ? a.Failure : Value.BadValue;
    }

    /// <summary>Whether a reference names cells on several sheets: SUBTOTAL and AGGREGATE take none of those.</summary>
    static bool OnSheets(Reference reference)
    {
        for (var area = reference; area != null; area = area.Next)
        {
            if (area.LastSheet != null)
                return true;
        }
        return false;
    }

    /// <summary>
    /// Goes through the cells of a reference that hold a value, rectangle by rectangle and row by row, as SUM does,
    /// passing over the hidden rows and the cells with subtotals where asked to. A cell passed over is not calculated.
    /// </summary>
    static void Walk(Evaluator e, Reference reference, Passing passing, ref Gathered gathered)
    {
        for (var area = reference; area != null; area = area.Next)
        {
            var sheet = area.Sheet;
            var range = area.Range;
            sheet.Load();
            var cells = sheet.Cells;
            for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
            {
                if (cells.Row(r) is not { Count: > 0 } row)
                    continue;
                if ((row.Flags & RowFlags.Hidden) != 0 && ((passing & Passing.Hidden) != 0 || (passing & Passing.Filtered) != 0 && Filtered(sheet, r)))
                    continue;
                var i = 0;
                if (range.Column > 0)
                {
                    i = row.Find(range.Column);
                    if (i < 0)
                        i = ~i;
                }
                while (i < row.Count)
                {
                    int column = row.Cells[i].Column;
                    if (column > range.LastColumn)
                        break;
                    if ((passing & Passing.Subtotals) != 0 && HasSubtotal(sheet, r, in row.Cells[i]))
                    {
                        i++;
                        continue;
                    }
                    if ((row.Cells[i].Flags & (CellFlags.Dirty | CellFlags.Busy)) != 0)
                    {
                        e.Calc.Demand(sheet, r, column);
                        row = cells.Row(r);
                        if (row == null)
                            break;
                        i = row.Find(column);
                        if (i < 0)
                        {
                            i = ~i;
                            continue;
                        }
                    }
                    if (row.Cells[i].Kind != ValueKind.Empty)
                        gathered.Take(Calculator.ValueOf(in row.Cells[i]), passing);
                    i++;
                }
            }
        }
    }

    /// <summary>
    /// Whether a hidden row is one a filter hid: one below the heading of a filter that filters by a column, the
    /// sheet's own or a table's. A sheet's rows do not say what hid them; Excel tells them apart by the filters alone
    /// (measured in workbooks Excel calculated: under a filter by a column, SUBTOTAL(9,...) passes over the hidden
    /// rows of its rows, in the columns beside the filter too; in a table whose filter filters by no column, the
    /// hidden rows count). A row hidden by hand under such a filter counts as the filter's as well.
    /// </summary>
    static bool Filtered(Worksheet sheet, int row)
    {
        var tables = sheet.Workbook.Tables;
        if (!filters.TryGetValue(sheet, out var known) || known.Version != tables.Version)
        {
            known = new FilterRows(tables.Version, FilterRowsOf(sheet, tables));
            filters.AddOrUpdate(sheet, known);
        }
        foreach (var (first, last) in known.Rows)
        {
            if (row >= first && row <= last)
                return true;
        }
        return false;
    }

    /// <summary>The rows of a sheet's filters that filter by a column, as found when the tables were as they are.</summary>
    sealed class FilterRows(int version, List<(int First, int Last)> rows)
    {
        public readonly int Version = version;
        public readonly List<(int First, int Last)> Rows = rows;
    }

    static readonly ConditionalWeakTable<Worksheet, FilterRows> filters = new();

    /// <summary>The rows below the headings of the filters on a sheet that filter by a column: its own and its tables'.</summary>
    static List<(int First, int Last)> FilterRowsOf(Worksheet sheet, Tables tables)
    {
        var rows = new List<(int First, int Last)>();
        foreach (var section in sheet.Sections)
        {
            if (section.Name != "autoFilter" || section.Markup is not { } markup)
                continue;
            try
            {
                using var reader = XmlReader.Create(new StringReader(markup), XmlOut.Fragment);
                string? area = null;
                var filtering = false;
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element)
                        continue;
                    if (reader.Depth == 0 && reader.LocalName == "autoFilter")
                        area = reader.GetAttribute("ref");
                    else if (reader.Depth == 1 && reader.LocalName == "filterColumn")
                        filtering = true;
                }
                if (filtering)
                    Take(area, rows);
            }
            catch (XmlException)
            {
            }
        }
        foreach (var table in tables)
        {
            if (!ReferenceEquals(table.Sheet, sheet) || table.Part is not { } part)
                continue;
            try
            {
                var filter = sheet.Workbook.Package.ReadXml(part).Root?.Elements().FirstOrDefault(element => element.Name.LocalName == "autoFilter");
                if (filter != null && filter.Elements().Any(element => element.Name.LocalName == "filterColumn"))
                    Take((string?)filter.Attribute("ref"), rows);
            }
            catch (XmlException)
            {
            }
        }
        return rows;

        static void Take(string? area, List<(int First, int Last)> rows)
        {
            if (area != null && RangeRef.TryParse(area, out var range) && range.LastRow > range.Row)
                rows.Add((range.Row + 1, range.LastRow));
        }
    }

    /// <summary>
    /// Whether a cell holds a subtotal: its formula has SUBTOTAL or AGGREGATE in it anywhere, however it is used
    /// (measured: =SUBTOTAL(9,N1:N3)*2, =IFERROR(SUBTOTAL(...),0), ="x"&amp;SUBTOTAL(...), =LET(x,SUBTOTAL(...),x)
    /// and =AGGREGATE(9,4,...) are passed over, =SUM(...) and =A4 where A4 is a subtotal are not, nor is a name that
    /// stands for one). The cells an array formula fills count as its own, the cells a dynamic one spills into too.
    /// </summary>
    static bool HasSubtotal(Worksheet sheet, int row, in Cell cell)
    {
        if (cell.Formula is { } formula)
            return HasSubtotal(formula);
        if ((cell.Flags & CellFlags.ArrayPart) == 0 || sheet.Filling(row, cell.Column) is not var (first, array, _) || array == null)
            return false;
        ref readonly var anchor = ref sheet.Cells.Find(first.Row, first.Column);
        return !Unsafe.IsNullRef(in anchor) && anchor.Formula is { } own && HasSubtotal(own);
    }

    static bool HasSubtotal(Formula formula)
    {
        var text = formula.Text;
        if (text.IndexOf("SUBTOTAL", StringComparison.OrdinalIgnoreCase) < 0 && text.IndexOf("AGGREGATE", StringComparison.OrdinalIgnoreCase) < 0)
            return false;
        return FormulaText.Parts(formula) is { } parts && Calls(parts.Root);
    }

    /// <summary>Whether a part of a formula calls SUBTOTAL or AGGREGATE, or has a part that does.</summary>
    static bool Calls(Node node)
    {
        for (; node is BinaryNode binary; node = binary.Left)
        {
            if (Calls(binary.Right))
                return true;
        }
        switch (node)
        {
            case FunctionNode function:
                var name = Plain(function.Name);
                if (name.Equals("SUBTOTAL", StringComparison.OrdinalIgnoreCase) || name.Equals("AGGREGATE", StringComparison.OrdinalIgnoreCase))
                    return true;
                foreach (var argument in function.Arguments)
                {
                    if (Calls(argument))
                        return true;
                }
                return false;
            case CallNode call:
                if (Calls(call.Target))
                    return true;
                foreach (var argument in call.Arguments)
                {
                    if (Calls(argument))
                        return true;
                }
                return false;
            case UnaryNode unary:
                return Calls(unary.Operand);
            case PostfixNode postfix:
                return Calls(postfix.Operand);
            case ParenNode paren:
                return Calls(paren.Inner);
            default:
                return false;
        }
    }

    /// <summary>
    /// The calculations SUBTOTAL and AGGREGATE share, over the numbers gathered, the same as the functions they are
    /// named for: COUNT counts the numbers, COUNTA every value (errors too, unless passed over); the others are the
    /// first error where there is one. Of no numbers, AVERAGE, STDEV, STDEVP, VAR and VARP are #DIV/0!, MEDIAN #NUM!,
    /// MODE.SNGL #N/A, and the others 0; STDEV and VAR need two.
    /// </summary>
    static Value Summary(int calculation, ref Gathered gathered)
    {
        var numbers = gathered.Numbers;
        switch (calculation)
        {
            case 2:
                return (double)numbers.Count;
            case 3:
                return (double)gathered.Values;
        }
        if (gathered.Failure.Kind == Kind.Error)
            return gathered.Failure;
        var n = numbers.Count;
        switch (calculation)
        {
            case 1:
            case 9:
                {
                    var tally = new Tally();
                    foreach (var x in numbers)
                        tally.Add(x);
                    if (calculation == 9)
                        return Value.Of(tally.Settled);
                    return n == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(tally.Settled, n));
                }
            case 4:
            case 5:
                {
                    if (n == 0)
                        return Value.Zero;
                    var (least, most) = (numbers[0], numbers[0]);
                    for (var i = 1; i < n; i++)
                    {
                        if (numbers[i] < least)
                            least = numbers[i];
                        else if (numbers[i] > most)
                            most = numbers[i];
                    }
                    return Value.Raw(calculation == 5 ? least : most);
                }
            case 6:
                {
                    // The first number as it is, times the others, as PRODUCT.
                    if (n == 0)
                        return Value.Zero;
                    var product = numbers[0];
                    for (var i = 1; i < n; i++)
                        product = Arithmetic.Multiply(product, numbers[i]);
                    return Value.Of(product);
                }
            case 7:
            case 8:
            case 10:
            case 11:
                {
                    var sample = calculation is 7 or 10;
                    if (n == 0 || sample && n == 1)
                        return Value.DivisionByZero;
                    var variance = Variance(numbers, sample);
                    return Value.Of(calculation is 7 or 8 ? Math.Sqrt(variance) : variance);
                }
            case 12:
                {
                    if (n == 0)
                        return Value.BadNumber;
                    numbers.Sort();
                    var middle = n / 2;
                    if ((n & 1) != 0)
                        return numbers[middle];
                    // As MEDIAN: of two too small to divide, their plain mean.
                    var sum = Arithmetic.Add(numbers[middle - 1], numbers[middle]);
                    return Arithmetic.TooSmall(sum) ? sum / 2 : Arithmetic.Divide(sum, 2);
                }
            default:
                return Commonest(numbers, all: false);
        }
    }
}
