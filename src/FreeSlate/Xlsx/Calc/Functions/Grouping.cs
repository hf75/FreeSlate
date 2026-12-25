using System.Diagnostics.CodeAnalysis;
using System.Text;

namespace FreeSlate.Xlsx.Calc;

// GROUPBY, PIVOTBY and PERCENTOF: values grouped by the keys beside them and summed up by a function, laid out the
// way Excel lays out the groups, their totals and their headers. All of it is measured against Excel; where a rule
// says "measured" without more, the questions in tests/corpus/xlsx/questions/arrays (16 to 21) ask it.
static partial class Functions
{
    static void RegisterGrouping()
    {
        Set("GROUPBY", static (ref Args a) => Grouped(ref a, pivot: false), FunctionFlags.TakesNothing | FunctionFlags.TakesErrors);
        Set("PIVOTBY", static (ref Args a) => Grouped(ref a, pivot: true), FunctionFlags.TakesNothing | FunctionFlags.TakesErrors);
        Set("PERCENTOF", PercentOf);
    }

    // ----------------------------------------------------------------------------------------------------------
    // PERCENTOF

    /// <summary>
    /// PERCENTOF(subset, all): the sum of the first over the sum of the second. In a range or an array only numbers
    /// count, and an error anywhere in one is #NUM!, and so is a function; a value written as it is counts the way SUM
    /// counts it (a text that reads as a number, a logical value) and its error is that error; the first argument
    /// decides before the second, and a whole of 0 is #DIV/0! (measured: PERCENTOF({1;#N/A},0) is #NUM!,
    /// PERCENTOF("a",1/0) #VALUE!, PERCENTOF(1,{TRUE}) #DIV/0!).
    /// </summary>
    static Value PercentOf(ref Args a)
    {
        var e = a.E;
        if (!Summed(e, a.Count > 0 ? a[0] : Value.Missing, out var part, out var failure)
            || !Summed(e, a.Count > 1 ? a[1] : Value.Missing, out var whole, out failure))
            return failure;
        return whole == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(part, whole));
    }

    /// <summary>The sum PERCENTOF takes of one of its arguments (see <see cref="PercentOf"/>); left out, 0.</summary>
    static bool Summed(Evaluator e, in Value value, out double sum, out Value failure)
    {
        (sum, failure) = (0, default);
        switch (value.Kind)
        {
            case Kind.Missing:
            case Kind.Empty:
                return true;
            case Kind.Lambda:
                failure = Value.BadNumber;
                return false;
        }
        var tally = new Tally();
        if (!e.EachNumber(new ReadOnlySpan<Value>(in value), ref tally, static (ref Tally t, double x) => t.Add(x), Evaluator.Counting.Plain, out failure))
        {
            if (value.IsArray || value.IsReference)
                failure = Value.BadNumber;
            return false;
        }
        sum = tally.Settled;
        if (double.IsFinite(sum))
            return true;
        failure = Value.BadNumber;
        return false;
    }

    // ----------------------------------------------------------------------------------------------------------
    // GROUPBY and PIVOTBY

    /// <summary>
    /// The words GROUPBY and PIVOTBY write themselves: the totals, the headers they make up and the name of a function
    /// made by LAMBDA. The German ones are measured; the English ones are not (the Excel the questions are asked of
    /// speaks German) and are those of Excel's English PivotTables and help pages.
    /// </summary>
    sealed class Wording(string total, string grandTotal, string rowField, string columnField, string valueField, string custom)
    {
        public readonly string Total = total, GrandTotal = grandTotal, RowField = rowField, ColumnField = columnField, ValueField = valueField, Custom = custom;
    }

    static readonly Wording germanWords = new("Gesamt", "Gesamtergebnis", "Zeilenfeld", "Spaltenfeld", "Wert", "BENUTZERDEFINIERT");
    static readonly Wording englishWords = new("Total", "Grand Total", "Row Field", "Column Field", "Value", "CUSTOM");

    /// <summary>
    /// A group of GROUPBY or PIVOTBY: the rows whose keys agree up to its level, below the group of the keys before
    /// it; the group of level 0 holds every row. A group shows the key it was found by first.
    /// </summary>
    sealed class Group(Group? parent, int level, Value key, int id)
    {
        public readonly Group? Parent = parent;
        public readonly int Level = level;
        public readonly Value Key = key;
        public readonly int Id = id;
        public readonly List<Group> Children = [];

        /// <summary>The rows it holds, as places among the rows grouped, in the order they come.</summary>
        public readonly List<int> Records = [];

        public Finder? Finder;

        /// <summary>Of the rows it holds, those in each group of the columns (PIVOTBY), by that group's number.</summary>
        public Dictionary<int, List<int>>? Crossed;
    }

    /// <summary>
    /// The groups below one group, found by their keys: keys are alike where they are of one kind and equal, texts
    /// where formulas take them for the same ("a" and "A", "ß" and "ss", not "a " and "a"), an empty cell only to
    /// an empty cell, a number only to the same number (measured: 1.5 and "1.5" are two groups). Texts in ASCII alone
    /// are found by a hash; any other text is held against every group, since it may be the same as a text of
    /// another length, but only once for each way it is written.
    /// </summary>
    sealed class Finder
    {
        readonly Dictionary<double, Group> numbers = [];
        readonly Dictionary<string, Group> written = new(StringComparer.Ordinal);
        readonly Dictionary<string, Group> plain = new(StringComparer.OrdinalIgnoreCase);
        readonly List<Group> others = [];
        readonly Dictionary<CellError, Group> errors = [];
        Dictionary<RichValue, Group>? rich;
        Group? empty, yes, no;

        public Group? Find(in Value key, Culture culture) => key.Kind switch
        {
            Kind.Number => numbers.GetValueOrDefault(key.Number == 0 ? 0 : key.Number),
            Kind.Logical => key.Number != 0 ? yes : no,
            Kind.Error => errors.GetValueOrDefault(key.Error),
            Kind.Text => Text(key.Text, culture),
            Kind.Rich => rich?.GetValueOrDefault(key.Rich!),
            _ => empty,
        };

        Group? Text(string text, Culture culture)
        {
            if (written.TryGetValue(text, out var group))
                return group;
            var ascii = Ascii.IsValid(text);
            if (ascii && plain.TryGetValue(text, out group) || Among(others, text, culture, out group) || !ascii && Among(plain.Values, text, culture, out group))
            {
                written[text] = group;
                return group;
            }
            return null;
        }

        static bool Among(IEnumerable<Group> groups, string text, Culture culture, [NotNullWhen(true)] out Group? found)
        {
            foreach (var group in groups)
            {
                if (culture.Same(group.Key.Text, text))
                {
                    found = group;
                    return true;
                }
            }
            found = null;
            return false;
        }

        public void Add(Group group)
        {
            var key = group.Key;
            switch (key.Kind)
            {
                case Kind.Number:
                    numbers[key.Number == 0 ? 0 : key.Number] = group;
                    break;
                case Kind.Logical:
                    if (key.Number != 0)
                        yes = group;
                    else
                        no = group;
                    break;
                case Kind.Error:
                    errors[key.Error] = group;
                    break;
                case Kind.Text:
                    written[key.Text] = group;
                    if (Ascii.IsValid(key.Text))
                        plain[key.Text] = group;
                    else
                        others.Add(group);
                    break;
                case Kind.Rich:
                    (rich ??= [])[key.Rich!] = group;
                    break;
                default:
                    empty = group;
                    break;
            }
        }
    }

    /// <summary>
    /// How the groups of one direction are put in order: each level of keys upwards (1) or downwards (-1), or all
    /// levels by what a series of results gives for each group; in a table (field relationship 1) by the indices
    /// one after the other as they are written.
    /// </summary>
    sealed class Arranging(int levels)
    {
        public readonly int[] Directions = Enumerable.Repeat(1, levels).ToArray();
        public readonly List<int> Items = [];
        public int Series = -1, Direction = 1;
    }

    /// <summary>
    /// The functions GROUPBY and PIVOTBY are given: one, a row of them whose results stand side by side, a column of
    /// them whose results stand one below the other; each with the name written over its results.
    /// </summary>
    sealed class Reckoning
    {
        public readonly List<Lambda> Functions = [];
        public readonly List<Value> Names = [];

        /// <summary>The results of the functions stand one below the other, each named in a column of its own.</summary>
        public bool Down;

        /// <summary>The functions came with names of their own.</summary>
        public bool Labeled;
    }

    /// <summary>
    /// GROUPBY(row fields, values, function, field headers, total depth, sort order, filter, field relationship) and
    /// PIVOTBY(row fields, column fields, values, function, field headers, row total depth, row sort order, column
    /// total depth, column sort order, filter, relative to): see <see cref="Grouping"/>.
    /// <para>
    /// Fields left out are none: every row belongs to one group, which has no total and no order of its own, so a depth
    /// or a sort index given for it is #VALUE! (measured: GROUPBY(,{1;2},SUM) is 3, PIVOTBY(,{"c";"d"},{1;2},SUM) the
    /// column keys above 1, 2 and 3; GROUPBY(,{1;2},SUM,,0) #VALUE!). Values left out leave the groups alone, whatever
    /// the function is, with empty places where the two directions of PIVOTBY meet (GROUPBY({"b";"a"},,5) is a, b and the
    /// word for the total). Excel itself breaks down over PIVOTBY without either fields; here it is GROUPBY without them.
    /// </para>
    /// </summary>
    static Value Grouped(ref Args a, bool pivot)
    {
        var e = a.E;
        var shift = pivot ? 1 : 0;
        // The arguments one by one, before anything is wrong with what they hold: an error given for one is that error,
        // by itself or, but for the fields, as the one cell it names (measured: GROUPBY(A1:A2,B1:B2,5,"x",1/0) is #VALUE! for the "x",
        // with 1.5 in its place #DIV/0!).
        var (asked, rowSorting, columnSorting, filtering) = (Given(ref a, 2 + shift), Given(ref a, 5 + shift), pivot ? Given(ref a, 8) : Value.Missing, Given(ref a, pivot ? 9 : 6));
        double? columnDepth = null;
        if (a[0].IsError)
            return a[0];
        if (pivot && a[1].IsError)
            return a[1];
        if (Lost(e, a[1 + shift], true, out var failure) || Lost(e, asked, true, out failure)
            || !Choice(e, Given(ref a, 3 + shift), out var headers, out failure) || !Choice(e, Given(ref a, 4 + shift), out var rowDepth, out failure) || Lost(e, rowSorting, false, out failure)
            || pivot && (!Choice(e, Given(ref a, 7), out columnDepth, out failure) || Lost(e, columnSorting, false, out failure))
            || Lost(e, filtering, false, out failure) || !Choice(e, Given(ref a, pivot ? 10 : 7), out var last, out failure))
            return failure;

        // The functions, which are not looked at where there are no values.
        var words = e.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? germanWords : englishWords;
        var reckoning = new Reckoning();
        if (!a[1 + shift].IsMissing && !Reckonings(e, asked, words, out reckoning, out failure))
            return failure;
        // The fields and the values: a range or an array each, a single value too; several rectangles are #VALUE!
        // (measured: GROUPBY((A2:A3,A4:A5),C2:C5,SUM)).
        ArrayValue? columnFields = null;
        if (!Field(e, a[0], out var rowFields, out failure) || pivot && !Field(e, a[1], out columnFields, out failure) || !Field(e, a[1 + shift], out var values, out failure))
            return failure;

        // One function serves each column of values, one column of values each function, or the functions go with the
        // columns one by one; anything else is #VALUE! (measured: two functions for three columns).
        var (width, given) = (values?.Columns ?? 0, reckoning.Functions.Count);
        var series = new List<(int Function, int Column)>();
        if (given == 1)
        {
            for (var j = 0; j < width; j++)
                series.Add((0, j));
        }
        else if (values == null || width == 1 || width == given)
        {
            for (var i = 0; i < given; i++)
                series.Add((i, width == 1 ? 0 : i));
        }
        else
            return Behind(CellError.Value, 45);
        // A function is given the values of a group alone, or with all the values it is measured against where it has
        // to be given two (PERCENTOF, LAMBDA(x,y,…)); one that cannot be given one or two is #VALUE! as a whole
        // (measured: GROUPBY(A2:A9,C2:C9,NOW), LAMBDA(x,y,z,1)).
        var two = new bool[given];
        for (var i = 0; i < given; i++)
        {
            var lambda = reckoning.Functions[i];
            if (lambda.Required > 2 || lambda.Parameters.Length < 1)
                return Behind(CellError.Value, 38);
            two[i] = lambda.Required == 2;
        }

        // Field headers 0 (none), 1 (there, not shown), 2 (none, made up), 3 (there and shown); a relationship 0
        // (keys in levels) or 1 (keys as a table); relative to 0 to 4 (measured: 4, -1, 1.5 and "a" are #VALUE!).
        if (headers is not (null or 0 or 1 or 2 or 3) || last is not (null or 0 or 1) && (!pivot || last is not (2 or 3 or 4)))
            return Value.BadValue;
        if ((rowFields ?? columnFields ?? values) is not { Rows: var count })
            return Behind(CellError.Value, !rowSorting.IsMissing || !columnSorting.IsMissing ? 47 : rowDepth != null || columnDepth != null ? 48 : 44);
        if (!Filtering(e, filtering, count, out var filter, out var keepAll, out failure))
            return failure;
        if ((values?.Rows ?? count) != count || (columnFields?.Rows ?? count) != count)
            return filter != null ? Value.BadValue : Behind(CellError.Value, 32);
        var table = !pivot && last == 1;

        // The rows beyond those that hold anything in any of the arrays (of whole columns) are all alike: one row
        // that comes so many times.
        var held = 0;
        foreach (var array in (ReadOnlySpan<ArrayValue?>)[rowFields, columnFields, values, filter])
        {
            if (array != null)
                held = Math.Max(held, Held(array));
        }
        held = Math.Min(held, count);
        int shown;
        if (headers is { } chosen)
            shown = (int)chosen;
        else
        {
            // Left out, there are headers where the values' first item is a text and those below it are none; texts
            // below a text are values, a text among others is #VALUE! (measured: {"v";"w";2;3} with COUNTA). The
            // fields themselves are not looked at.
            shown = 0;
            if (values != null && Item(values, 0, 0).IsText)
            {
                var (texts, others) = (false, false);
                for (var r = 1; r < held; r++)
                {
                    if (Item(values, r, 0).IsText)
                        texts = true;
                    else
                        others = true;
                }
                if (Math.Max(held, 1) < count)
                {
                    if (Item(values, Math.Max(held, 1), 0).IsText)
                        texts = true;
                    else
                        others = true;
                }
                if (texts && others)
                    return Behind(CellError.Value, 33);
                shown = texts ? 0 : 1;
            }
        }
        // The rows grouped: those below the headers that the filter keeps (the headers are kept either way); none is
        // #VALUE! (measured: GROUPBY(A2:A9,C2:C9,SUM,,,,C2:C9>100)).
        var first = shown is 1 or 3 ? 1 : 0;
        if (filter != null && Unfit(filter, first, held) is { } unfit)
            return unfit;
        var rows = new List<int>();
        for (var r = first; r < held; r++)
        {
            if (Kept(filter, keepAll, r))
                rows.Add(r);
        }
        var (tail, tailWeight) = (-1, 0);
        var tailStart = Math.Max(held, first);
        if (tailStart < count && Kept(filter, keepAll, tailStart))
        {
            (tail, tailWeight) = (rows.Count, count - tailStart);
            rows.Add(tailStart);
        }
        if (rows.Count == 0)
            return first > 0 ? Behind(CellError.Value, 42) : Value.BadValue;

        // The sort indices: a level of keys, or past the keys the series of results to sort by (in a column of
        // results the first; across the columns of PIVOTBY the totals of the first). Each once, none 0, a series alone
        // where the keys are in levels (measured: {3,1} and {1,1} are #VALUE!, {2,-1} sorts the first level down).
        // Totals: 0 none, 1 a grand total, 2 and more subtotals of the levels before too, below the groups; less than
        // 0 the same above them. Left out, a grand total, but where the groups of several levels are sorted by their
        // results, subtotals of every level (measured: GROUPBY(A2:B9,C2:C9,SUM,,,-3)). A table has no subtotals.
        var (keys, columnKeys) = (rowFields?.Columns ?? 0, columnFields?.Columns ?? 0);
        if (!Ordered(e, rowSorting, keys, reckoning.Down || values == null ? 1 : series.Count, rowDepth, table, out var rowOrder, out var rowTotal, out failure)
            || !Ordered(e, columnSorting, columnKeys, 1, columnDepth, false, out var columnOrder, out var columnTotal, out failure))
            return failure;

        var grouping = new Grouping(e, values, rows, tail, tailWeight, reckoning, two, series, pivot, pivot ? (int)(last ?? 0) : 0);
        if (!grouping.Build(rowFields, keys, columnFields, columnKeys))
            return Value.BadNumber;
        var rowLines = grouping.Lines(true, rowOrder, rowTotal, table);
        var columnLines = grouping.Lines(false, columnOrder, columnTotal, false);
        return grouping.Laid(rowLines, columnLines, rowFields, columnFields, shown, words,
            Math.Abs(rowTotal) >= 2 ? words.GrandTotal : words.Total, Math.Abs(columnTotal) >= 2 ? words.GrandTotal : words.Total);
    }

    /// <summary>Excel's number for totals of more levels than there are keys, or of a part of one (measured: a depth of 2 for one key, 1.5 and 99).</summary>
    const int TooDeep = 39;

    /// <summary>An argument as it was given; left out, missing.</summary>
    static Value Given(ref Args a, int index) => index < a.Count ? a[index] : Value.Missing;

    /// <summary>The rows of an array that may hold something: those beyond are its one value for the rest.</summary>
    static int Held(ArrayValue array) => array.IsDense ? array.Rows : array.HeldRows;

    /// <summary>An item of the fields or values: an empty one is empty, a reference (an item of OFFSET's array) #VALUE!.</summary>
    static Value Item(ArrayValue array, int row, int column)
    {
        var item = array[row, column];
        return item.Kind switch
        {
            Kind.Missing => Value.Empty,
            Kind.Reference => Value.BadValue,
            _ => item,
        };
    }

    /// <summary>
    /// Whether an argument that may be cells or an array is lost from the first: an error, by itself or in the one cell it names, or several
    /// rectangles of cells; for the values and the functions, which are <paramref name="needed"/>, one empty cell too.
    /// </summary>
    static bool Lost(Evaluator e, in Value value, bool needed, out Value failure)
    {
        failure = Value.BadValue;
        if (value.IsReference)
        {
            if (!value.Reference.IsSimple)
                return true;
            if (!value.Reference.IsSingleCell)
                return false;
            var held = e.Spreadable(value);
            if (held.IsError)
                failure = held;
            return held.IsError || needed && held.IsEmpty;
        }
        if (value.IsError)
            failure = value;
        return value.IsError;
    }

    /// <summary>
    /// How the groups of one direction are sorted and how many levels of totals they have; false with the error where the one or the other cannot be:
    /// more sort indices than there are keys, any where there are none, a depth beyond the keys or no whole number.
    /// </summary>
    static bool Ordered(Evaluator e, in Value sorting, int keys, int series, double? depth, bool table, out Arranging order, out int total, out Value failure)
    {
        (order, total) = (new Arranging(keys), 0);
        if (keys == 0 && !sorting.IsMissing)
        {
            failure = Behind(CellError.Value, 47);
            return false;
        }
        var indices = new List<int>();
        if (!SortIndices(e, sorting, Math.Max(keys, 1), indices, out failure))
            return false;
        if (!Arranged(indices, keys, series, out order))
        {
            failure = Value.BadValue;
            return false;
        }
        if (keys == 0 && depth != null)
        {
            failure = Behind(CellError.Value, 48);
            return false;
        }
        var levels = depth ?? (keys == 0 ? 0 : !table && order.Series >= 0 && keys >= 2 ? keys : 1);
        if (Math.Abs(levels) > keys || levels != Math.Floor(levels))
        {
            failure = Behind(CellError.Value, TooDeep);
            return false;
        }
        total = (int)levels;
        if (table && Math.Abs(total) > 1)
        {
            failure = Behind(CellError.Value, 46);
            return false;
        }
        return true;
    }

    /// <summary>
    /// The fields or the values GROUPBY and PIVOTBY are given, as an array; null where they are left out. An empty value is
    /// #VALUE! for either, one empty cell for the values (measured: GROUPBY(Z99,5,SUM) works, GROUPBY(5,Z99,SUM) and
    /// GROUPBY(+Z99,5,SUM) do not).
    /// </summary>
    static bool Field(Evaluator e, in Value value, out ArrayValue? array, out Value failure)
    {
        array = null;
        failure = default;
        switch (value.Kind)
        {
            case Kind.Missing:
                return true;
            case Kind.Error:
                failure = value;
                return false;
            case Kind.Empty:
            case Kind.Lambda:
            case Kind.Reference when !value.Reference.IsSimple:
                failure = Value.BadValue;
                return false;
        }
        return e.ToArray(value, out array, out failure);
    }

    /// <summary>
    /// The functions GROUPBY and PIVOTBY are given (see <see cref="Reckoning"/>). A row of functions is laid out side
    /// by side, a column of them one below the other, any other shape of them is #VALUE!. With anything but functions
    /// among them, the functions are the first row and their names the second, or else the first column and their
    /// names the second (laid out one below the other); what stands beyond is passed over (measured: HSTACK(SUM,"s")
    /// names SUM "s" in a column, VSTACK(SUM,"s") in a row above, HSTACK(SUM,"s",MAX) is SUM named "s",
    /// HSTACK("s",SUM) and HSTACK(SUM,MAX,"s") are #VALUE!), but more than two rows of more than two columns are #VALUE!
    /// whatever they hold. A function where the first name is wanted is #VALUE!, where another is wanted that name is #CALC!, as a
    /// function in a cell is. A function named alone is named in the culture's language (SUMME), one made by LAMBDA by a word
    /// for it (BENUTZERDEFINIERT).
    /// </summary>
    static bool Reckonings(Evaluator e, in Value value, Wording words, out Reckoning reckoning, out Value failure)
    {
        reckoning = new Reckoning();
        failure = default;
        if (value.IsLambda)
        {
            reckoning.Functions.Add(value.Lambda);
            reckoning.Names.Add(Named(e, value.Lambda, words));
            return true;
        }
        if (value.IsError)
        {
            failure = value;
            return false;
        }
        if (!value.IsArray)
        {
            failure = e.Spreadable(value).IsEmpty ? Value.BadValue : Behind(CellError.Value, value.IsMissing ? 35 : 37);
            return false;
        }
        var array = value.Array;
        var (rows, columns) = (array.Rows, array.Columns);
        if (rows > 2 && columns > 2)
        {
            failure = Behind(CellError.Value, 36);
            return false;
        }
        if (Lambdas(array, rows, columns))
        {
            if (rows > 1 && columns > 1)
            {
                failure = Behind(CellError.Value, 37);
                return false;
            }
            reckoning.Down = rows > 1;
            for (var k = 0; k < rows * columns; k++)
            {
                var lambda = array.At(k).Lambda;
                reckoning.Functions.Add(lambda);
                reckoning.Names.Add(Named(e, lambda, words));
            }
            return true;
        }
        int count;
        if (rows >= 2 && Lambdas(array, 1, columns))
            (count, reckoning.Down) = (columns, false);
        else if (columns >= 2 && Lambdas(array, rows, 1))
            (count, reckoning.Down) = (rows, true);
        else
        {
            failure = Behind(CellError.Value, 37);
            return false;
        }
        reckoning.Labeled = true;
        for (var k = 0; k < count; k++)
        {
            var (function, name) = reckoning.Down ? (array[k, 0], array[k, 1]) : (array[0, k], array[1, k]);
            switch (name.Kind)
            {
                case Kind.Lambda when k == 0:
                    failure = Behind(CellError.Value, 37);
                    return false;
                case Kind.Lambda:
                    name = Value.BadCalculation;
                    break;
                case Kind.Reference:
                    failure = Value.BadValue;
                    return false;
                case Kind.Error:
                    failure = name;
                    return false;
                case Kind.Missing:
                    name = Value.Empty;
                    break;
            }
            reckoning.Functions.Add(function.Lambda);
            reckoning.Names.Add(name);
        }
        return true;

        static bool Lambdas(ArrayValue array, int rows, int columns)
        {
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < columns; c++)
                {
                    if (!array[r, c].IsLambda)
                        return false;
                }
            }
            return true;
        }
    }

    /// <summary>The name written over a function's results.</summary>
    static Value Named(Evaluator e, Lambda lambda, Wording words) =>
        Value.Of(lambda.Named is { } function ? e.Culture.FunctionName(function.Name) : words.Custom);

    /// <summary>
    /// A number given as one value (field headers, a total depth, field relationship, relative to): left out, none; an empty
    /// cell 0, a logical value 1 or 0, a text that reads as a number that number; a text that reads as none is #VALUE!
    /// (measured: "-1" is -1, Z99 0). Whether it is a whole number and one of those wanted is looked at later.
    /// </summary>
    static bool Choice(Evaluator e, in Value value, out double? choice, out Value failure)
    {
        (choice, failure) = (null, default);
        if (value.IsMissing)
            return true;
        if (value.IsError)
        {
            failure = value;
            return false;
        }
        if (value.IsLambda || value.IsArray)
        {
            failure = Value.BadValue;
            return false;
        }
        if (!e.ToNumber(value, out var number, out failure))
            return false;
        choice = number;
        return true;
    }

    /// <summary>
    /// The sort indices: a number, or the numbers of an array or a range in their order. Anything else among them is
    /// #VALUE!, an error too, but an error given alone is that error (measured: "1", TRUE, Z99, 1.5 and {1,#N/A} are
    /// #VALUE!, 1/0 #DIV/0!), and so are more of them than <paramref name="most"/>, whatever they are.
    /// </summary>
    static bool SortIndices(Evaluator e, in Value value, int most, List<int> indices, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Missing:
                return true;
            case Kind.Error:
                failure = value;
                return false;
            case Kind.Number:
                if (Index(value.Number, indices))
                    return true;
                failure = Value.BadValue;
                return false;
            case Kind.Array:
            case Kind.Reference when value.Reference.IsSimple:
                break;
            default:
                failure = Value.BadValue;
                return false;
        }
        if (!e.ToArray(value, out var array, out failure))
            return false;
        if (array.Count > most)
        {
            failure = Behind(CellError.Value, 40);
            return false;
        }
        for (var k = 0; k < array.Count; k++)
        {
            var item = array.At(k);
            if (!item.IsNumber || !Index(item.Number, indices))
            {
                failure = Value.BadValue;
                return false;
            }
        }
        return true;

        static bool Index(double number, List<int> indices)
        {
            if (number != Math.Floor(number) || number == 0 || Math.Abs(number) > 1024)
                return false;
            indices.Add((int)number);
            return true;
        }
    }

    /// <summary>
    /// The filter: a column as long as the fields whose items keep a row where they are TRUE or a number other than 0,
    /// or a single value for every row; an error given alone is that error, a row of values #VALUE! (measured). Its
    /// items are looked at in <see cref="Unfit"/>, once the headers are known.
    /// </summary>
    static bool Filtering(Evaluator e, in Value value, int count, out ArrayValue? filter, out bool all, out Value failure)
    {
        (filter, all, failure) = (null, true, default);
        switch (value.Kind)
        {
            case Kind.Missing:
                return true;
            case Kind.Error:
                failure = value;
                return false;
            case Kind.Lambda:
            case Kind.Reference when !value.Reference.IsSimple:
                failure = Value.BadValue;
                return false;
        }
        if (!e.ToArray(value, out var array, out failure))
            return false;
        if (array.Rows == 1 && array.Columns == 1)
        {
            var item = array[0, 0];
            switch (item.Kind)
            {
                case Kind.Number:
                case Kind.Logical:
                    all = item.Number != 0;
                    return true;
                case Kind.Empty:
                case Kind.Missing:
                    all = false;
                    return true;
                case Kind.Error:
                    failure = item;
                    return false;
                default:
                    failure = Value.BadValue;
                    return false;
            }
        }
        if (array.Columns != 1 || array.Rows != count)
        {
            failure = Value.BadValue;
            return false;
        }
        filter = array;
        return true;
    }

    /// <summary>
    /// What is wrong with the items of a filter: below the headers a text or an error is #VALUE!; the item beside the
    /// headers is passed over, but for an error, which is that error (measured: {1;#N/A;1} is #VALUE!, with headers
    /// VSTACK("x",C2:C9>25) filters and VSTACK(1/0,C2:C9>25) is #DIV/0!). Null where nothing is.
    /// </summary>
    static Value? Unfit(ArrayValue filter, int first, int held)
    {
        if (first > 0 && filter[0, 0].IsError)
            return filter[0, 0];
        for (var r = first; r <= Math.Max(held, first) && r < filter.Rows; r++)
        {
            if (filter[r, 0].Kind is not (Kind.Number or Kind.Logical or Kind.Empty or Kind.Missing))
                return Value.BadValue;
        }
        return null;
    }

    /// <summary>Whether the filter keeps a row.</summary>
    static bool Kept(ArrayValue? filter, bool all, int row)
    {
        if (filter == null)
            return all;
        var item = filter[row, 0];
        return item.Kind is Kind.Number or Kind.Logical && item.Number != 0;
    }

    /// <summary>
    /// The order of the groups of one direction from its sort indices (see <see cref="Grouped"/>); false where they
    /// are #VALUE!, in a table too (measured: {3,1} with field relationship 1).
    /// </summary>
    static bool Arranged(List<int> indices, int keys, int room, out Arranging arranging)
    {
        arranging = new Arranging(keys);
        var seen = new HashSet<int>();
        foreach (var index in indices)
        {
            var place = Math.Abs(index);
            if (place > keys + room || !seen.Add(place))
                return false;
            var direction = Math.Sign(index);
            arranging.Items.Add(index);
            if (place <= keys)
                arranging.Directions[place - 1] = direction;
            else
            {
                if (arranging.Series >= 0)
                    return false;
                (arranging.Series, arranging.Direction) = (place - keys - 1, direction);
            }
        }
        return arranging.Series < 0 || indices.Count == 1;
    }

    /// <summary>
    /// The groups of GROUPBY or PIVOTBY, the results of the functions for them and the array they are laid out in.
    /// <para>
    /// The rows are grouped by the keys of their row fields, level by level (a table of whole rows of keys where the
    /// field relationship is 1), and in PIVOTBY by those of their column fields too; each group is given the values
    /// of its rows of each column of values, in their order, as a column of an array (measured: TYPE is 64, ISREF
    /// FALSE), and the result goes where the group's row meets its column. A place where no rows meet is an empty
    /// text, and so are the keys beside a subtotal; a group of empty keys shows an empty cell. A function that gives an
    /// array or a reference gives #VALUE! there, one that gives a function #CALC! (measured: LAMBDA(x,{5}), LAMBDA(x,A3)).
    /// </para>
    /// <para>
    /// A function given two values is given as the second the values of the rows it is measured against: in GROUPBY
    /// all rows kept; in PIVOTBY those of the column (relative to 0), of the row (1), all (2), of the row in the column
    /// one level up (3) or of the column in the row one level up (4) (measured with PERCENTOF and ARRAYTOTEXT).
    /// </para>
    /// <para>
    /// The keys go upwards: numbers, texts, logical values, errors, as SORT has them, with empty keys last either way
    /// (measured: GROUPBY(K1:K4,…,-1) puts the empty one last). Sorted by results, every level goes by the results of
    /// its groups, and groups with the same results keep the order of their keys upwards.
    /// </para>
    /// </summary>
    sealed class Grouping(Evaluator e, ArrayValue? values, List<int> rows, int tail, int tailWeight, Reckoning reckoning, bool[] two,
        List<(int Function, int Column)> series, bool pivot, int relative)
    {
        readonly State state = e.Here;
        readonly Culture culture = e.Culture;
        readonly Dictionary<long, Value> cells = [];
        readonly Dictionary<(List<int>, int), Value> taken = [];
        Group[] rowLeaves = [], columnLeaves = [];
        int columnGroups;
        public Group RowRoot = null!, ColumnRoot = null!;

        /// <summary>Groups the rows by their keys in both directions; false where there are too many groups to lay out.</summary>
        public bool Build(ArrayValue? rowFields, int rowKeys, ArrayValue? columnFields, int columnKeys)
        {
            (RowRoot, rowLeaves, _) = Tree(rowFields, rowKeys);
            (ColumnRoot, columnLeaves, columnGroups) = Tree(columnFields, columnKeys);
            return columnGroups < 1 << 20;
        }

        (Group Root, Group[] Leaves, int Groups) Tree(ArrayValue? fields, int keys)
        {
            var groups = 0;
            var root = new Group(null, 0, Value.Empty, groups++);
            var leaves = new Group[rows.Count];
            for (var place = 0; place < rows.Count; place++)
            {
                var row = rows[place];
                var group = root;
                group.Records.Add(place);
                for (var level = 0; level < keys; level++)
                {
                    var key = Item(fields!, row, level);
                    if (key.IsLambda)
                        key = Value.BadValue;
                    group.Finder ??= new Finder();
                    var child = group.Finder.Find(key, culture);
                    if (child == null)
                    {
                        child = new Group(group, level + 1, key, groups++);
                        group.Children.Add(child);
                        group.Finder.Add(child);
                    }
                    child.Records.Add(place);
                    group = child;
                }
                leaves[place] = group;
            }
            return (root, leaves, groups);
        }

        /// <summary>
        /// The groups of one direction in the order they are laid out, totals among them where they go; the one group of
        /// everything where the direction has no keys, and none where there are no values either.
        /// </summary>
        public List<Group> Lines(bool across, Arranging arranging, int depth, bool table)
        {
            var root = across ? RowRoot : ColumnRoot;
            var lines = new List<Group>();
            if (root.Children.Count == 0)
            {
                if (values != null)
                    lines.Add(root);
                return lines;
            }
            if (depth < 0)
                lines.Add(root);
            if (table)
            {
                var leaves = new List<Group>();
                Leaves(root, leaves);
                var paths = new Dictionary<Group, Value[]>();
                foreach (var leaf in leaves)
                    paths[leaf] = Path(leaf);
                Order(leaves, (x, y) => Tabled(x, y, paths, arranging));
                lines.AddRange(leaves);
            }
            else
            {
                Arrange(root, arranging, across);
                foreach (var child in root.Children)
                    Walk(child, depth, lines);
            }
            if (depth > 0)
                lines.Add(root);
            return lines;
        }

        static void Leaves(Group group, List<Group> leaves)
        {
            if (group.Children.Count == 0)
                leaves.Add(group);
            foreach (var child in group.Children)
                Leaves(child, leaves);
        }

        static Value[] Path(Group group)
        {
            var path = new Value[group.Level];
            for (var at = group; at.Parent != null; at = at.Parent)
                path[at.Level - 1] = at.Key;
            return path;
        }

        static void Walk(Group group, int depth, List<Group> lines)
        {
            if (group.Children.Count == 0)
            {
                lines.Add(group);
                return;
            }
            var total = group.Level < Math.Abs(depth);
            if (total && depth < 0)
                lines.Add(group);
            foreach (var child in group.Children)
                Walk(child, depth, lines);
            if (total && depth > 0)
                lines.Add(group);
        }

        /// <summary>Puts the groups below a group in order, and theirs.</summary>
        void Arrange(Group group, Arranging arranging, bool across)
        {
            if (group.Children.Count == 0)
                return;
            if (arranging.Series < 0)
            {
                var direction = arranging.Directions[group.Level];
                Order(group.Children, (x, y) => Keyed(x.Key, y.Key, direction, culture));
            }
            else
            {
                Order(group.Children, (x, y) => Keyed(x.Key, y.Key, 1, culture));
                Order(group.Children, (x, y) => Keyed(Total(x, arranging.Series, across), Total(y, arranging.Series, across), arranging.Direction, culture));
            }
            foreach (var child in group.Children)
                Arrange(child, arranging, across);
        }

        /// <summary>The order of two rows of a table: by the sort indices as written, then by the keys left upwards.</summary>
        int Tabled(Group x, Group y, Dictionary<Group, Value[]> paths, Arranging arranging)
        {
            var (a, b) = (paths[x], paths[y]);
            foreach (var index in arranging.Items)
            {
                var place = Math.Abs(index);
                var order = place <= a.Length
                    ? Keyed(a[place - 1], b[place - 1], Math.Sign(index), culture)
                    : Keyed(Total(x, arranging.Series, true), Total(y, arranging.Series, true), Math.Sign(index), culture);
                if (order != 0)
                    return order;
            }
            for (var level = 0; level < a.Length; level++)
            {
                if (arranging.Items.Contains(level + 1) || arranging.Items.Contains(-level - 1))
                    continue;
                var order = Keyed(a[level], b[level], 1, culture);
                if (order != 0)
                    return order;
            }
            return 0;
        }

        /// <summary>The order of two keys or results upwards (1) or downwards (-1): empty ones last either way.</summary>
        static int Keyed(in Value x, in Value y, int direction, Culture culture)
        {
            var (emptyX, emptyY) = (x.Kind is Kind.Empty, y.Kind is Kind.Empty);
            return emptyX || emptyY ? emptyX.CompareTo(emptyY) : direction * Sorted(x, y, culture);
        }

        /// <summary>Sorts groups, keeping the order of those alike.</summary>
        static void Order(List<Group> groups, Comparison<Group> comparison)
        {
            var items = groups.ToArray();
            var places = new int[items.Length];
            for (var i = 0; i < places.Length; i++)
                places[i] = i;
            System.Array.Sort(places, (int x, int y) =>
            {
                var order = comparison(items[x], items[y]);
                return order != 0 ? order : x.CompareTo(y);
            });
            groups.Clear();
            foreach (var place in places)
                groups.Add(items[place]);
        }

        /// <summary>The result a group is sorted by: in its row of the totals, or in its column of them.</summary>
        Value Total(Group group, int at, bool across) => across ? Cell(group, ColumnRoot, at) : Cell(RowRoot, group, at);

        /// <summary>The rows two groups of the two directions hold both.</summary>
        List<int> Within(Group row, Group column)
        {
            if (column.Parent == null)
                return row.Records;
            if (row.Parent == null)
                return column.Records;
            row.Crossed ??= Crossed(row);
            return row.Crossed.TryGetValue(column.Id, out var places) ? places : [];
        }

        Dictionary<int, List<int>> Crossed(Group row)
        {
            var crossed = new Dictionary<int, List<int>>();
            foreach (var place in row.Records)
            {
                for (var group = columnLeaves[place]; group.Parent != null; group = group.Parent)
                {
                    if (!crossed.TryGetValue(group.Id, out var places))
                        crossed[group.Id] = places = [];
                    places.Add(place);
                }
            }
            return crossed;
        }

        /// <summary>The values of some rows in a column of values, as a column of an array.</summary>
        Value Taken(List<int> places, int column)
        {
            if (taken.TryGetValue((places, column), out var known))
                return known;
            var withTail = tail >= 0 && places.Count > 0 && places[^1] == tail;
            var listed = places.Count - (withTail ? 1 : 0);
            var array = new ArrayValue(listed + (withTail ? tailWeight : 0), 1, listed, 1, withTail ? Item(values!, rows[tail], column) : Value.Empty);
            for (var i = 0; i < listed; i++)
                array[i, 0] = Item(values!, rows[places[i]], column);
            return taken[(places, column)] = Value.Of(array);
        }

        /// <summary>The result of a series of results where a group of rows meets a group of columns.</summary>
        public Value Cell(Group row, Group column, int at)
        {
            if (values == null)
                return Value.NoText;
            var key = ((long)row.Id * columnGroups + column.Id) * series.Count + at;
            if (cells.TryGetValue(key, out var known))
                return known;
            var places = Within(row, column);
            Value result;
            if (places.Count == 0)
                result = Value.NoText;
            else
            {
                var (function, valueColumn) = series[at];
                var lambda = reckoning.Functions[function];
                var x = Taken(places, valueColumn);
                var given = two[function] ? new[] { x, Taken(Against(row, column), valueColumn) } : new[] { x };
                result = e.Invoke(lambda, given, state);
                result = result.Kind switch
                {
                    Kind.Array or Kind.Reference => Value.BadValue,
                    Kind.Lambda => Value.BadCalculation,
                    Kind.Missing => Value.Zero,
                    _ => result,
                };
            }
            return cells[key] = result;
        }

        /// <summary>The rows a result is measured against (see <see cref="Grouping"/>).</summary>
        List<int> Against(Group row, Group column) => !pivot ? RowRoot.Records : relative switch
        {
            0 => column.Records,
            1 => row.Records,
            2 => RowRoot.Records,
            3 => Within(row, column.Parent ?? column),
            _ => Within(row.Parent ?? row, column),
        };

        /// <summary>
        /// The array the groups are laid out in. Above the results: in PIVOTBY a row with the headers of the column
        /// fields (shown headers; joined by the list separator), a row for each level of column keys (the total's word
        /// at the first), a row with the names of the functions (several side by side, or named), and a row with the
        /// headers of the row fields and of the values (shown headers). Beside the results: the row keys, and the names
        /// of the functions where they stand one below the other, with the values' headers where each goes with a
        /// column of values of its own (shown headers); PIVOTBY then writes the row fields' headers beside the last
        /// row of column keys and has no row of headers of its own (measured).
        /// </summary>
        public Value Laid(List<Group> rowLines, List<Group> columnLines, ArrayValue? rowFields, ArrayValue? columnFields, int shown, Wording words,
            string rowWord, string columnWord)
        {
            var (keys, columnKeys) = (rowFields?.Columns ?? 0, columnFields?.Columns ?? 0);
            var crossed = columnKeys > 0;
            var count = Math.Max(series.Count, 1);
            var down = reckoning.Down;
            var across = down ? 1 : count;
            var named = reckoning.Labeled || reckoning.Functions.Count > 1;
            var headers = shown >= 2;
            var valueNames = down && values!.Columns > 1 && headers;
            var headerRow = headers && !(crossed && valueNames);
            var corner = keys + (down ? 1 : 0) + (valueNames ? 1 : 0);
            var width = (long)corner + (long)columnLines.Count * across;
            var top = (crossed && headers ? 1 : 0) + columnKeys + (named && !down ? 1 : 0) + (headerRow ? 1 : 0);
            var height = top + (long)rowLines.Count * (down ? count : 1);
            if (width * height > ArrayValue.Largest)
                return Value.BadNumber;
            var result = new ArrayValue((int)height, (int)width);
            var row = 0;
            if (crossed && headers)
            {
                for (var c = 0; c < width; c++)
                    result[row, c] = c == corner ? Joined(columnFields!, columnKeys, shown, words) : Value.NoText;
                row++;
            }
            for (var level = 1; level <= columnKeys; level++, row++)
            {
                for (var c = 0; c < corner; c++)
                    result[row, c] = valueNames && level == columnKeys && c < keys ? Header(rowFields!, c, shown, words.RowField) : Value.NoText;
                for (var i = 0; i < columnLines.Count; i++)
                {
                    var key = KeyAt(columnLines[i], level, columnWord);
                    for (var t = 0; t < across; t++)
                        result[row, corner + i * across + t] = key;
                }
            }
            if (named && !down)
            {
                for (var c = 0; c < corner; c++)
                    result[row, c] = Value.NoText;
                for (var i = 0; i < columnLines.Count; i++)
                {
                    for (var t = 0; t < across; t++)
                        result[row, corner + i * across + t] = reckoning.Names[series[t].Function];
                }
                row++;
            }
            if (headerRow)
            {
                for (var c = 0; c < corner; c++)
                    result[row, c] = c < keys ? Header(rowFields!, c, shown, words.RowField) : Value.NoText;
                for (var i = 0; i < columnLines.Count; i++)
                {
                    for (var t = 0; t < across; t++)
                    {
                        result[row, corner + i * across + t] = values == null ? Value.NoText : down
                            ? values.Columns == 1 ? Header(values, 0, shown, words.ValueField) : Value.NoText
                            : Header(values, series[t].Column, shown, words.ValueField);
                    }
                }
                row++;
            }
            // One function over several columns of values: see Placing.
            var crowded = reckoning.Functions.Count == 1 && count > 1;
            var columnSources = Placing(columnLines, across, across, crossed && crowded && !down);
            var rowSources = Placing(rowLines, down ? count : 1, 1, crowded && down);
            for (var r = 0; r < rowSources.Length; r++, row++)
            {
                var (line, at) = (rowLines[r / (down ? count : 1)], r % (down ? count : 1));
                for (var level = 1; level <= keys; level++)
                    result[row, level - 1] = KeyAt(line, level, rowWord);
                if (down)
                {
                    result[row, keys] = reckoning.Names[series[at].Function];
                    if (valueNames)
                        result[row, keys + 1] = Header(values!, series[at].Column, shown, words.ValueField);
                }
                var (fromRow, rowSeries) = rowSources[r];
                for (var p = 0; p < columnSources.Length; p++)
                {
                    var (fromColumn, columnSeries) = columnSources[p];
                    result[row, corner + p] = fromRow < 0 || fromColumn < 0
                        ? Value.NoText : Cell(rowLines[fromRow], columnLines[fromColumn], down ? rowSeries : columnSeries);
                }
            }
            return Value.Of(result);
        }

        /// <summary>
        /// Which group of one direction and which of its results each place for results shows (a group takes as many
        /// places as it has results, in its column or one below the other): its own, but where one function serves
        /// several columns of values (crowded). There Excel puts the results as if the groups took fewer places, with
        /// the totals after the groups below them: one below the other, each group's from its own first place on as if
        /// the groups took one place each; side by side in PIVOTBY, the groups' where they belong, a total's from the
        /// first place of the groups below it on, as many places on as there are groups below it. Where results meet,
        /// a group's win over a total's, the later group's over the earlier's, and an inner total's over an outer's;
        /// where totals go before the groups, each keeps what it shows with them after (measured:
        /// PIVOTBY({1;2;1},{"x";"x";"x"},{1,4;2,5;3,6},SUM) shows 10 and nothing under the total, {"x";"y";"x"} nothing;
        /// GROUPBY({1;2;1},{1,4;2,5;3,6},HSTACK(SUM,"s")) shows 4, 2, 5, 15 and nothing twice; with totals of several
        /// levels as well).
        /// </summary>
        static (int Line, int Series)[] Placing(List<Group> lines, int size, int stride, bool crowded)
        {
            var sources = new (int Line, int Series)[lines.Count * size];
            for (var p = 0; p < sources.Length; p++)
                sources[p] = (p / size, p % size);
            if (!crowded || size == 1)
                return sources;
            var below = new Dictionary<Group, int>();
            foreach (var line in lines)
            {
                for (var above = line.Parent; above != null; above = above.Parent)
                    below[above] = below.GetValueOrDefault(above) + 1;
            }
            // The order with each total after the groups below it.
            var after = new List<int>(lines.Count);
            var open = new Stack<int>();
            for (var i = 0; i < lines.Count; i++)
            {
                while (open.Count > 0 && !Under(lines[i], lines[open.Peek()]))
                    after.Add(open.Pop());
                if (lines[i].Children.Count > 0)
                    open.Push(i);
                else
                    after.Add(i);
            }
            while (open.Count > 0)
                after.Add(open.Pop());
            var placed = new (int Line, int Series)[sources.Length];
            System.Array.Fill(placed, (-1, 0));
            // Written in this order, each over what was there: the totals, outer before inner, then the groups.
            for (var j = after.Count - 1; j >= 0; j--)
            {
                if (lines[after[j]].Children.Count > 0)
                {
                    var count = below.GetValueOrDefault(lines[after[j]]);
                    Put(placed, after[j], (j - count) * stride + count, size);
                }
            }
            for (var j = 0; j < after.Count; j++)
            {
                if (lines[after[j]].Children.Count == 0)
                    Put(placed, after[j], j * stride, size);
            }
            var at = new int[lines.Count];
            for (var j = 0; j < after.Count; j++)
                at[after[j]] = j;
            for (var i = 0; i < lines.Count; i++)
            {
                for (var t = 0; t < size; t++)
                    sources[i * size + t] = placed[at[i] * size + t];
            }
            return sources;

            static void Put((int Line, int Series)[] placed, int line, int start, int size)
            {
                for (var t = 0; t < size && start + t < placed.Length; t++)
                    placed[start + t] = (line, t);
            }

            static bool Under(Group group, Group total)
            {
                for (var above = group.Parent; above != null; above = above.Parent)
                {
                    if (above == total)
                        return true;
                }
                return false;
            }
        }

        /// <summary>The key a line of groups shows for a level: its own and those above it, nothing below; the totals' word at the first level of the grand total.</summary>
        static Value KeyAt(Group group, int level, string word)
        {
            if (group.Parent == null)
                return level == 1 ? Value.Of(word) : Value.NoText;
            if (level > group.Level)
                return Value.NoText;
            while (group.Level > level)
                group = group.Parent!;
            return group.Key;
        }

        /// <summary>A field's header: its first item where headers are shown, else made up ("Zeilenfeld 1").</summary>
        static Value Header(ArrayValue fields, int column, int shown, string word) =>
            shown == 3 ? Item(fields, 0, column) : Value.Of(word + " " + (column + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));

        /// <summary>
        /// The headers of the column fields in one text, joined by the list separator and a blank (measured: "x; p",
        /// "1,5; WAHR", a single 5 as "5").
        /// </summary>
        Value Joined(ArrayValue columnFields, int columnKeys, int shown, Wording words)
        {
            var joined = new StringBuilder();
            for (var c = 0; c < columnKeys; c++)
            {
                if (!e.ToText(Header(columnFields, c, shown, words.ColumnField), out var text, out var failure))
                    return failure;
                if (c > 0)
                    joined.Append(culture.ListSeparator).Append(' ');
                joined.Append(text);
            }
            return Value.Of(joined.ToString());
        }
    }
}
