using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Rows and columns of values a function looks through: the cells of a range, read as they are needed, or the items
/// of an array.
/// </summary>
readonly struct Block
{
    readonly Evaluator e;
    readonly Worksheet? sheet;
    readonly RangeRef range;
    readonly ArrayValue? array;

    public readonly int Rows, Columns;

    /// <summary>The rows and columns that may hold something: every item beyond them is empty.</summary>
    public readonly int FilledRows, FilledColumns;

    Block(Evaluator e, Reference reference)
    {
        this.e = e;
        (sheet, range, array) = (reference.Sheet, reference.Range, null);
        (Rows, Columns) = (range.Rows, range.Columns);
        sheet.Load();
        FilledRows = Math.Clamp(sheet.Cells.RowCount - range.Row, 0, Rows);
        FilledColumns = Columns;
    }

    Block(Evaluator e, ArrayValue array)
    {
        this.e = e;
        (sheet, range, this.array) = (null, default, array);
        (Rows, Columns) = (array.Rows, array.Columns);
        var whole = array.IsDense || !array.Rest.IsEmpty;
        (FilledRows, FilledColumns) = whole ? (Rows, Columns) : (array.HeldRows, array.HeldColumns);
    }

    public Value this[int row, int column] => array != null ? array[row, column] : e.Calc.Read(sheet!, range.Row + row, range.Column + column);

    /// <summary>The cells behind the block, where it is a range.</summary>
    public Reference? Cells(int row, int column, int lastRow, int lastColumn) =>
        sheet == null ? null : new Reference(sheet, new RangeRef(range.Row + row, range.Column + column, range.Row + lastRow, range.Column + lastColumn));

    public bool IsRange => sheet != null;

    /// <summary>
    /// An item as MAP, REDUCE and SCAN hand it to their function: the cell itself where the block is a range (measured:
    /// MAP(A1:A3,LAMBDA(v,ROW(v))) is 1, 2, 3, and ISBLANK(v) is TRUE for an empty one), its value in an array.
    /// </summary>
    public Value Handed(int row, int column) => Cells(row, column, row, column) is { } cell ? Value.Of(cell) : array![row, column];

    /// <summary>A range, an array or a single value as a block; false with the error where it is none (several rectangles, an error value).</summary>
    public static bool From(Evaluator e, in Value value, out Block block, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Reference when value.Reference.IsSimple:
                block = new Block(e, value.Reference);
                return true;
            case Kind.Array:
                block = new Block(e, value.Array);
                return true;
            case Kind.Reference:
            case Kind.Lambda:
                (block, failure) = (default, Value.BadValue);
                return false;
            case Kind.Error:
                (block, failure) = (default, value);
                return false;
            default:
                var single = new ArrayValue(1, 1);
                single[0, 0] = value.IsMissing ? Value.Empty : value;
                block = new Block(e, single);
                return true;
        }
    }
}

/// <summary>
/// A pattern of COUNTIF, MATCH or SEARCH: a question mark stands for any one character, an asterisk for any number of
/// them, and a tilde makes the character after it stand for itself. The stretches of text between them are held
/// against stretches of the same length and fit where the two are the same as texts: the sharp s fits its capital,
/// and "ßs" fits "sß", both being "sss" (measured).
/// </summary>
sealed class Wildcards
{
    public static bool Has(string pattern) => pattern.AsSpan().IndexOfAny('*', '?', '~') >= 0;

    /// <summary>A question mark, an asterisk, or a stretch of text ('a').</summary>
    readonly (char Kind, string Text)[] parts;

    /// <param name="open">Whether the pattern need only fit the beginning of a text (SEARCH).</param>
    public Wildcards(string pattern, bool open = false)
    {
        var list = new List<(char, string)>();
        var text = new System.Text.StringBuilder();
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c is '*' or '?')
            {
                if (text.Length > 0)
                {
                    list.Add(('a', text.ToString()));
                    text.Clear();
                }
                // Asterisks in a row are one.
                if (c == '?' || list.Count == 0 || list[^1].Item1 != '*')
                    list.Add((c, ""));
                continue;
            }
            if (c == '~')
            {
                // A tilde at the very end stands for nothing.
                if (i + 1 >= pattern.Length)
                    break;
                c = pattern[++i];
            }
            text.Append(c);
        }
        if (text.Length > 0)
            list.Add(('a', text.ToString()));
        if (open && (list.Count == 0 || list[^1].Item1 != '*'))
            list.Add(('*', ""));
        parts = [.. list];
    }

    /// <summary>Whether a text as a whole fits the pattern, by a culture's rules or, without one, to the letter.</summary>
    public bool Match(ReadOnlySpan<char> text, Culture? culture)
    {
        var (p, t) = (0, 0);
        var (star, mark) = (-1, 0);
        while (true)
        {
            if (p < parts.Length)
            {
                var (kind, stretch) = parts[p];
                if (kind == '*')
                {
                    (star, mark) = (p++, t);
                    continue;
                }
                if (kind == '?' ? t < text.Length : t + stretch.Length <= text.Length
                        && (culture == null ? text.Slice(t, stretch.Length).SequenceEqual(stretch) : culture.SameStretch(stretch, text.Slice(t, stretch.Length))))
                {
                    p++;
                    t += kind == '?' ? 1 : stretch.Length;
                    continue;
                }
            }
            else if (t == text.Length)
                return true;
            // The last asterisk takes one character more.
            if (star < 0 || mark >= text.Length)
                return false;
            p = star + 1;
            t = ++mark;
        }
    }
}

// Looking values up and working with references.
static partial class Functions
{
    static void RegisterLookup()
    {
        Set("INDEX", Index);
        Set("MATCH", Match);
        Set("VLOOKUP", static (ref Args a) => TableLookup(ref a, vertical: true));
        Set("HLOOKUP", static (ref Args a) => TableLookup(ref a, vertical: false));
        Set("LOOKUP", Lookup);
        Set("OFFSET", Offset, FunctionFlags.KeepsReferences);
        Set("INDIRECT", static (ref Args a) =>
        {
            var (text, a1) = (a.Text(0), a.Bool(1, true));
            return a.Failed ? a.Failure : a.E.Indirect(text, a1);
        }, FunctionFlags.KeepsReferences);
        Set("ROW", static (ref Args a) => RowOrColumn(ref a, row: true));
        Set("COLUMN", static (ref Args a) => RowOrColumn(ref a, row: false));
        Set("ROWS", static (ref Args a) => a[0].IsError ? a[0] : OneRectangle(a[0]) is { IsError: true } bad ? bad : Evaluator.Shape(a[0]).Rows);
        Set("COLUMNS", static (ref Args a) => a[0].IsError ? a[0] : OneRectangle(a[0]) is { IsError: true } bad ? bad : Evaluator.Shape(a[0]).Columns);
        Set("AREAS", static (ref Args a) =>
            a[0].IsReference ? a[0].Reference.LastSheet != null ? Value.BadValue : a[0].Reference.Areas : a[0].IsError ? a[0] : Value.BadValue);
        Set("TRANSPOSE", static (ref Args a) =>
        {
            // One value turned is an array too, of one item (measured: SUMPRODUCT(TRANSPOSE(Z99),5) is 0, where
            // SUMPRODUCT(Z99,5) has no array).
            if (!a[0].IsArray)
                return a[0].IsError ? a[0] : OneItem(a[0].IsReference ? a.E.One(a[0]) : a[0].IsMissing ? Value.Empty : a[0]);
            var source = a[0].Array;
            if (source.Count > ArrayValue.Largest)
                return Value.BadNumber;
            var turned = new ArrayValue(source.Columns, source.Rows);
            for (var r = 0; r < source.Rows; r++)
            {
                for (var c = 0; c < source.Columns; c++)
                    turned[c, r] = source[r, c];
            }
            turned.HasReferences = source.HasReferences;
            return Value.Of(turned);
        });
        Set("ADDRESS", Address);
        Set("GETPIVOTDATA", PivotData, FunctionFlags.TakesCells);
    }

    /// <summary>
    /// GETPIVOTDATA(data field, cell of a pivot table, field, item, …), or in its old form GETPIVOTDATA(cell, "names"): the
    /// value a pivot table shows, #REF! where it shows none.
    /// </summary>
    static Value PivotData(ref Args a)
    {
        var e = a.E;
        if (a.Count == 2 && Table(a[0]) is { } old && Table(a[1]) == null)
        {
            var names = First(e, a[1]);
            return names.IsError ? names : Shown(e, old, Pivot.PivotLookup.Find(old, Name(e, names)));
        }
        var data = First(e, a[0]);
        if (data.IsError)
            return data;
        if (a[1].IsError)
            return a[1];
        if (a.Count % 2 != 0 || Table(a[1]) is not { } table)
            return CellError.Reference;
        var items = new List<Pivot.PivotLookup.Asked>();
        for (var i = 2; i < a.Count; i += 2)
        {
            var (field, item) = (First(e, a[i]), First(e, a[i + 1]));
            if (field.IsError || item.IsError)
                return field.IsError ? field : item;
            items.Add(new(Name(e, field), item.Kind switch
            {
                Kind.Number => Pivot.PivotValue.FromNumber(item.Number),
                Kind.Logical => Pivot.PivotValue.FromLogical(item.Number != 0),
                // An argument left out is the blank item, as Excel writes it for a cell pointed at (PivotTable.DataFormula).
                Kind.Missing => Pivot.PivotValue.Missing,
                _ => Pivot.PivotValue.FromText(Name(e, item)),
            }));
        }
        return Shown(e, table, Pivot.PivotLookup.Find(table, Name(e, data), items));

        static Pivot.PivotTable? Table(in Value value) =>
            value.IsReference ? Pivot.PivotLookup.At(value.Reference.Sheet, value.Reference.Range.Row, value.Reference.Range.Column) : null;

        static string Name(Evaluator e, in Value value) => value.Kind switch
        {
            Kind.Text => value.Text,
            Kind.Number => e.Culture.General(value.Number),
            Kind.Logical => e.Culture.Logical(value.Number != 0),
            _ => "",
        };

        static Value Shown(Evaluator e, Pivot.PivotTable table, Pivot.PivotLookup.Answer answer)
        {
            if (answer.Unknown)
                return e.NotAvailable("the lines of a pivot table");
            if (answer.Error is { } error)
                return error;
            var value = e.Calc.Read(table.Sheet, answer.Cell!.Value.Row, answer.Cell.Value.Column);
            return value.Kind == Kind.Empty ? Value.Zero : value;
        }
    }

    /// <summary>
    /// INDEX(range or array, row, column, area): the cell or item at a row and column, counted from one; row or
    /// column zero (or left out) means all of them, so INDEX gives a whole row or column too. Of a range the result
    /// is a reference.
    /// </summary>
    static Value Index(ref Args a)
    {
        ref readonly var source = ref a[0];
        if (source.IsError)
            return source;
        var (row, column) = (a.Near(1), a.Near(2));
        if (a.Failed)
            return a.Failure;
        if (row < 0 || column < 0)
            return Value.BadValue;
        var one = a.Count == 2;
        if (source.IsReference)
        {
            var reference = source.Reference;
            var area = a.Near(3, 1);
            if (a.Failed)
                return a.Failure;
            if (area < 1)
                return Value.BadValue;
            for (var i = 1; i < area && reference != null; i++)
                reference = reference.Next!;
            if (reference == null)
                return Value.BadReference;
            if (reference.LastSheet != null)
                return Value.BadValue;
            var range = reference.Range;
            // One number alone counts along a single row.
            if (one && range.Rows == 1)
                (row, column) = (0, row);
            else if (one && range.Columns > 1)
            {
                // Or along a single column; cells in several rows and columns have no one line to count along
                // (measured: #REF!, whatever the number).
                return Value.BadReference;
            }
            if (row > range.Rows || column > range.Columns)
                return Value.BadReference;
            return Value.Of(new Reference(reference.Sheet, new RangeRef(
                row == 0 ? range.Row : range.Row + row - 1, column == 0 ? range.Column : range.Column + column - 1,
                row == 0 ? range.LastRow : range.Row + row - 1, column == 0 ? range.LastColumn : range.Column + column - 1)));
        }
        // An array or a single value is one area: none before the first, none after it.
        if (a.Count > 3)
        {
            var area = a.Near(3);
            if (a.Failed)
                return a.Failure;
            if (area != 1)
                return area < 1 ? Value.BadValue : Value.BadReference;
        }
        if (!source.IsArray)
        {
            // A single value is an array of one.
            return row > 1 || column > 1 ? Value.BadReference : source.IsMissing ? Value.Empty : source;
        }
        var array = source.Array;
        // The ranges OFFSET gives for several rows at once are no rows to count along (measured; with row and column the item is given).
        if (one && array.HasReferences)
            return Value.BadValue;
        // One number alone counts along a single row and gives the item there; a row of a single column or a column of
        // a single row is still an array, though of one item (measured: TYPE(INDEX({1,2},2)) is 1, TYPE(INDEX({1;2},2))
        // and TYPE(INDEX({1,2},0,2)) are 64).
        if (one && array.Rows == 1)
            return row > array.Columns ? Value.BadReference : row == 0 ? source : array[0, row - 1];
        if (row > array.Rows || column > array.Columns)
            return Value.BadReference;
        if (row > 0 && column > 0)
            return array[row - 1, column - 1];
        if (row == 0 && column == 0)
            return source;
        var part = row > 0 ? new ArrayValue(1, array.Columns) : new ArrayValue(array.Rows, 1);
        if (part.Count > ArrayValue.Largest)
            return Value.BadNumber;
        if (row > 0)
        {
            for (var c = 0; c < array.Columns; c++)
                part[0, c] = array[row - 1, c];
        }
        else
        {
            for (var r = 0; r < array.Rows; r++)
                part[r, 0] = array[r, column - 1];
        }
        part.HasReferences = array.HasReferences;
        return Value.Of(part);
    }

    /// <summary>The error a function that takes one rectangle of cells gives for more: #REF! for several rectangles, #VALUE! for the cells of several sheets.</summary>
    static Value OneRectangle(in Value value) =>
        !value.IsReference ? default : value.Reference.Next != null ? Value.BadReference : value.Reference.LastSheet != null ? Value.BadValue : default;

    /// <summary>
    /// The rows and columns MATCH, VLOOKUP and HLOOKUP look through: a range or an array. In one value they find
    /// nothing (MATCH(2, 2, 0) is #N/A, MATCH("a", "a", 0) is #VALUE!), nor in several rectangles; the cells of
    /// several sheets are no value for them.
    /// </summary>
    static bool Table(Evaluator e, in Value value, out Block block, out Value failure)
    {
        block = default;
        if (value.IsError)
            failure = value;
        else if (value.IsReference && value.Reference.LastSheet != null)
            failure = Value.BadValue;
        else if (!value.IsReference && !value.IsArray)
            // In one value nothing is found; a text that is no number is not even a value to look through.
            failure = value.IsText && !e.ToNumber(value, out _, out _) ? Value.BadValue : Value.NA;
        else if (!Block.From(e, value, out block, out _))
            failure = Value.NA;
        else
        {
            failure = default;
            return true;
        }
        return false;
    }

    /// <summary>What a looked-up value is held against: its kind decides which cells can match at all.</summary>
    static Kind KindOf(in Value value) => value.Kind is Kind.Empty or Kind.Missing ? Kind.Number : value.Kind;

    /// <summary>The order of a cell's value and the value looked up, both of one kind.</summary>
    static int Order(in Value cell, in Value lookup, Culture culture) => lookup.Kind switch
    {
        Kind.Text => culture.Compare(cell.Text, lookup.Text),
        Kind.Rich => RichShown.Compare(cell.Rich!, lookup.Rich!, culture),
        _ => cell.Number.CompareTo(lookup.Kind is Kind.Empty or Kind.Missing ? 0 : lookup.Number),
    };

    /// <summary>
    /// The place of a value in a row or column of values, counted from zero; -1 where it is not found.
    /// Mode 0 finds the first value equal to it (a text may hold wildcards); mode 1 the last value not greater, by
    /// halving a row sorted upwards as Excel halves it; mode -1 the last value not smaller before the first smaller one,
    /// going through a row sorted downwards. Values of another kind than the one looked up are passed over; <paramref name="leaves"/>
    /// makes the halving turn to the lower half at one, as MATCH does in a range by the rules of Lotus 1-2-3.
    /// </summary>
    static int Find(Evaluator e, in Value lookup, in Block block, bool vertical, int mode, bool leaves = false)
    {
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        var kind = KindOf(lookup);
        if (kind is not (Kind.Number or Kind.Text or Kind.Logical or Kind.Rich))
            return -1;
        if (mode == 0)
        {
            var pattern = kind == Kind.Text && Wildcards.Has(lookup.Text) ? new Wildcards(lookup.Text) : null;
            for (var i = 0; i < filled; i++)
            {
                var cell = vertical ? block[i, 0] : block[0, i];
                if (cell.Kind != kind)
                    continue;
                // A text is found where it is the same and as long: "ss" does not find "ß" here, as it does where texts are compared.
                if (kind == Kind.Text
                        ? pattern != null ? pattern.Match(cell.Text, e.Culture) : e.Culture.SameWritten(cell.Text, lookup.Text)
                        : kind == Kind.Rich ? cell.Rich == lookup.Rich : cell.Number == (lookup.Kind is Kind.Empty or Kind.Missing ? 0 : lookup.Number))
                    return i;
            }
            return -1;
        }
        if (mode < 0)
        {
            // Downwards the values are taken one after the other from the first, as long as none is smaller than the
            // one looked up; one equal to it ends the search (measured: in 5, 1, 4, 3 the value 3 is found at 5).
            var last = -1;
            for (var i = 0; i < filled; i++)
            {
                var cell = vertical ? block[i, 0] : block[0, i];
                if (cell.Kind != kind)
                    continue;
                var order = Order(cell, lookup, e.Culture);
                if (order == 0)
                    return i;
                if (order < 0)
                    break;
                last = i;
            }
            return last;
        }
        // Halving as Excel halves (measured: 7,000 searches in rows of mixed kinds, sorted or not, agree): the first
        // value of the kind looked up from the middle to the upper end is taken, and where there is none the lower
        // half is left. A value equal to the one looked up ends the search, at the last of the equal values right
        // after it; a smaller one leaves the values from it on, a greater one those before it. The halving goes over
        // the whole range, empty cells after the last value too (measured: in A1:A40 and A:A ten values are not
        // found where they are found in A1:A10), the empty ones passed over at once.
        var (low, high, best) = (0, (vertical ? block.Rows : block.Columns) - 1, -1);
        while (low <= high)
        {
            var middle = low + (high - low) / 2;
            var at = middle;
            Value cell = default;
            for (var end = Math.Min(high, filled - 1); at <= end; at++)
            {
                cell = vertical ? block[at, 0] : block[0, at];
                if (cell.Kind == kind)
                    break;
            }
            if (at > high || at >= filled || at > middle && leaves)
            {
                high = middle - 1;
                continue;
            }
            var order = Order(cell, lookup, e.Culture);
            if (order == 0)
            {
                while (at + 1 < filled && (vertical ? block[at + 1, 0] : block[0, at + 1]) is var next && next.Kind == kind
                       && Order(next, lookup, e.Culture) == 0)
                    at++;
                return at;
            }
            if (order < 0)
            {
                best = at;
                low = at + 1;
            }
            else
                high = at - 1;
        }
        return best;
    }

    /// <summary>
    /// Whether a text is longer than MATCH, VLOOKUP, HLOOKUP, LOOKUP, SEARCH and the criteria of COUNTIF, SUMIF and their like take: 255 characters. Longer ones give #VALUE!, though the cell with the same
    /// text is there; XMATCH, XLOOKUP and FIND take them (measured: tests/corpus/xlsx/questions/vba/vbaexcel1/21-further-parts).
    /// </summary>
    internal static bool IsTooLong(in Value looked) => looked.IsText && looked.Text.Length > 255;

    /// <summary>MATCH(value, row or column, mode): the place of a value, counted from one.</summary>
    static Value Match(ref Args a)
    {
        ref readonly var lookup = ref a[0];
        double mode = 1;
        if (a.Count > 2 && a[2].IsReference)
        {
            // A range for the kind of match is cut to the cell in the formula's row or column, in a formula of any
            // kind; where the formula stands beside the range, the answer is #REF!.
            var cell = a.E.Intersect(a[2].Reference);
            if (cell.IsError)
                return Value.BadReference;
            if (!a.E.ToNumber(cell, out mode, out var bad))
                return bad;
        }
        else if (a.Count > 2)
            mode = a.Number(2);
        if (a.Failed)
            return a.Failure;
        if (IsTooLong(lookup))
            return Value.BadValue;
        if (!Table(a.E, a[1], out var block, out var failure))
            return failure;
        if (block.Rows > 1 && block.Columns > 1)
            return Value.NA;
        var vertical = block.Columns == 1;
        var found = a.E.Lotus && mode == 0 ? LotusEqual(a.E, lookup, block, vertical, wildcards: true)
            : a.E.Lotus && block.IsRange && KindOf(lookup) == Kind.Number ? LotusPlace(lookup.IsNumber ? lookup.Number : 0, block, vertical, mode < 0)
            : Find(a.E, lookup, block, vertical, Math.Sign(mode), leaves: a.E.Lotus && block.IsRange);
        return found < 0 ? Value.NA : found + 1;
    }

    /// <summary>
    /// VLOOKUP and HLOOKUP: the value in a column (row) of a table, in the row (column) where the first column (row) holds
    /// the value looked up. Where the number of the column comes from makes a difference (measured): a value, written or
    /// calculated, is read with the other arguments, and a text that is no number is #VALUE! whether or not anything is
    /// found; a cell or the items of an array are only looked at once the row is found, and what is no number there, an
    /// error too, is #REF!. A number below 1 is #VALUE! with a reason of its own beside it, one beyond the table #REF!.
    /// </summary>
    static Value TableLookup(ref Args a, bool vertical)
    {
        ref readonly var lookup = ref a[0];
        ref readonly var place = ref a[2];
        var given = place.Kind is not (Kind.Reference or Kind.Array);
        var index = given ? a.Near(2) : 0;
        var approximate = a.Bool(3, true);
        if (IsTooLong(lookup))
            return Value.BadValue;
        if (!Table(a.E, a[1], out var block, out var failure))
            return a.Failed && !a[1].IsError ? a.Failure : failure;
        if (a.Failed)
            return a.Failure;
        // The value is looked up first: where it is not found, a wrong column does not matter. By the rules of Lotus 1-2-3 a
        // text is found only where it is the same, whatever the last argument says, and what is not found is #VALUE!.
        var lotus = a.E.Lotus;
        var found = !lotus ? Find(a.E, lookup, block, vertical, approximate ? 1 : 0)
            : approximate && !lookup.IsText ? LotusUpTo(a.E, lookup, block, vertical) : LotusEqual(a.E, lookup, block, vertical, wildcards: false);
        if (found < 0)
            return lotus ? Behind(CellError.Value, vertical ? 2 : 4) : Value.NA;
        var width = vertical ? block.Columns : block.Rows;
        if (place.IsArray)
        {
            // Several columns at once: the values of all of them, or one error where one of them is none of the table's.
            var wanted = place.Array;
            if (wanted.Count > ArrayValue.Largest)
                return Value.BadNumber;
            var values = new ArrayValue(wanted.Rows, wanted.Columns);
            var placed = false;
            for (var r = 0; r < wanted.Rows; r++)
            {
                for (var c = 0; c < wanted.Columns; c++)
                {
                    if (!a.E.ToNumber(wanted[r, c], out var number, out _))
                        return Value.BadReference;
                    var column = Evaluator.Whole(Arithmetic.Near(number));
                    if (column < 1)
                        return Behind(CellError.Value, vertical ? 1 : 3);
                    if (column > width)
                        return Value.BadReference;
                    // By the rules of Lotus 1-2-3 the column a text is looked up in gives its place, counted from zero, and
                    // what follows it here is 0 (measured: of {1,2} the second, of {2,1} none).
                    values[r, c] = placed ? Value.Zero : lotus && lookup.IsText && column == 1 ? found : vertical ? block[found, column - 1] : block[column - 1, found];
                    placed |= lotus && lookup.IsText && column == 1;
                }
            }
            return Value.Of(values);
        }
        if (!given)
        {
            if (!a.E.ToNumber(place, out var number, out _))
                return Value.BadReference;
            index = Evaluator.Whole(Arithmetic.Near(number));
        }
        if (index < 1)
            return Behind(CellError.Value, vertical ? 1 : 3);
        if (index > width)
            return Value.BadReference;
        if (lotus && lookup.IsText && index == 1)
            return found;
        return vertical ? block[found, index - 1] : block[index - 1, found];
    }

    /// <summary>
    /// LOOKUP(value, row or column, results): the result at the place of the last value not greater than the one
    /// looked up. With two arguments the array's first column (or row, where it is wider than tall) is looked
    /// through and its last gives the result.
    /// </summary>
    static Value Lookup(ref Args a)
    {
        ref readonly var lookup = ref a[0];
        if (IsTooLong(lookup))
            return Value.BadValue;
        if (!Block.From(a.E, a[1], out var block, out var failure))
            return failure;
        var vertical = block.Rows >= block.Columns;
        var found = a.E.Lotus ? LotusUpTo(a.E, lookup, block, vertical) : Find(a.E, lookup, block, vertical, 1);
        if (found < 0)
            return Value.NA;
        if (!a.Has(2))
            return vertical ? block[found, block.Columns - 1] : block[block.Rows - 1, found];
        if (!Block.From(a.E, a[2], out var results, out failure))
            return failure;
        if (results.Rows > 1 && results.Columns > 1)
            return Value.NA;
        // The results run along their own direction, whatever the direction of the values looked through; from one cell on
        // along that of the values (measured: LOOKUP(2,{1,2,3},G1) is H1, LOOKUP(2,{1;2;3},G1) G2).
        var along = results.Columns == 1 && (results.Rows > 1 || vertical);
        if (found >= (along ? results.Rows : results.Columns))
        {
            // A range of results shorter than the values goes on beyond its end, as far as the values do.
            if (results.Cells(along ? found : 0, along ? 0 : found, along ? found : 0, along ? 0 : found) is { } beyond
                && beyond.Range.LastRow < Grid.Rows && beyond.Range.LastColumn < Grid.Columns)
                return a.E.Calc.Read(beyond.Sheet, beyond.Range.Row, beyond.Range.Column);
            return Value.NA;
        }
        return along ? results[found, 0] : results[0, found];
    }

    /// <summary>OFFSET(range, rows, columns, height, width): a range moved by rows and columns and given a new size.</summary>
    static Value Offset(ref Args a)
    {
        if (!a[0].IsReference)
            return a[0].IsError ? a[0] : Value.BadValue;
        var reference = a[0].Reference;
        if (!reference.IsSimple)
            return Value.BadValue;
        var range = reference.Range;
        var (rows, columns) = (a.Int(1), a.Int(2));
        var height = a.Has(3) ? a.Number(3) : range.Rows;
        var width = a.Has(4) ? a.Number(4) : range.Columns;
        if (a.Failed)
            return a.Failure;
        if (height == 0 || width == 0)
            return Value.BadReference;
        // A negative size counts back from the first cell. What is behind the decimal point is cut off, but the sign
        // stays: half a row is the row before the first and the first, minus half a row the first and the one after.
        double top = (double)range.Row + rows, left = (double)range.Column + columns;
        double bottom = top + Math.Truncate(height) - Math.Sign(height), right = left + Math.Truncate(width) - Math.Sign(width);
        if (bottom < top)
            (top, bottom) = (bottom, top);
        if (right < left)
            (left, right) = (right, left);
        if (top < 0 || left < 0 || bottom >= Grid.Rows || right >= Grid.Columns)
            return Value.BadReference;
        return Value.Of(new Reference(reference.Sheet, new RangeRef((int)top, (int)left, (int)bottom, (int)right)));
    }

    /// <summary>ROW and COLUMN: the number of a reference's row or column (of a range: of each), or of the formula's own cell.</summary>
    static Value RowOrColumn(ref Args a, bool row)
    {
        var e = a.E;
        RangeRef range;
        if (a.Count == 0)
        {
            // The formula's own cell; an array formula's cells each give their own. An argument left empty is no cell
            // (measured: ROW(IF(TRUE,)) is #VALUE!).
            range = e.Mode == FormulaKind.Array ? e.Range : new RangeRef(e.Row, e.Column, e.Row, e.Column);
        }
        else if (a[0].IsReference && a[0].Reference.IsSimple)
            range = a[0].Reference.Range;
        else
            return a[0].IsError ? a[0] : OneRectangle(a[0]) is { IsError: true } bad ? bad : Value.BadValue;
        var first = (row ? range.Row : range.Column) + 1;
        var count = row ? range.Rows : range.Columns;
        if (count == 1)
            return first;
        var numbers = row ? new ArrayValue(count, 1) : new ArrayValue(1, count);
        var held = numbers.Held;
        for (var i = 0; i < count; i++)
            held[i] = Value.Raw(first + i);
        return Value.Of(numbers);
    }

    /// <summary>ADDRESS(row, column, kind, A1 style, sheet): a cell's name as a text.</summary>
    static Value Address(ref Args a)
    {
        var (row, column) = (a.Near(0), a.Near(1));
        var kind = a.Has(2) ? a.Near(2) : 1;
        var a1 = !a.Has(3) || a.Bool(3);
        var sheet = a.Has(4) ? a.Text(4) : null;
        if (a.Failed)
            return a.Failure;
        // A column left empty is none, where a row left empty and either as an empty cell is 0 (measured: ADDRESS(,7,4,FALSE)
        // is R[0]C[7] written short, ADDRESS(3,,4,FALSE) #VALUE!).
        if (kind is < 1 or > 4 || !a.Has(1))
            return Value.BadValue;
        var (rowFixed, columnFixed) = (kind is 1 or 2, kind is 1 or 3);
        var culture = a.E.Book.Culture;
        string text;
        if (a1)
        {
            if (row < 1 || row > Grid.Rows || column < 1 || column > Grid.Columns)
                return Value.BadValue;
            text = $"{(columnFixed ? "$" : "")}{CellRef.ColumnName(column - 1)}{(rowFixed ? "$" : "")}{row}";
        }
        else
        {
            // By numbers, in the culture's letters: a fixed row or column by its number, one counted from the formula's
            // cell by its distance in brackets, which is shorter than the sheet; no distance, no brackets.
            if (rowFixed ? row < 1 || row > Grid.Rows : Math.Abs(row) >= Grid.Rows)
                return Value.BadValue;
            if (columnFixed ? column < 1 || column > Grid.Columns : Math.Abs(column) >= Grid.Columns)
                return Value.BadValue;
            text = Part(culture.RowLetter, row, rowFixed) + Part(culture.ColumnLetter, column, columnFixed);
        }
        return sheet == null ? text : culture.SheetName(sheet) + "!" + text;

        string Part(char letter, int number, bool isFixed) =>
            isFixed ? $"{letter}{number}" : number == 0 ? letter.ToString() : $"{letter}{culture.OffsetOpen}{number}{culture.OffsetClose}";
    }
}
