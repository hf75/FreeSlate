using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// A column of the model as calculation reads it: for each row the code of its value, 0 for a blank, and what is worked out from these once and
/// then kept: the order of the values, the rows of each value, the numbers they stand for.
/// </summary>
sealed class ColumnStore
{
    public readonly TableStore Table;
    public readonly int Index;
    public readonly string Name;
    public readonly DaxType Type;

    /// <summary>The column of the model; null for one a query defines.</summary>
    public readonly ModelColumn? Model;

    /// <summary>How its values are shown, as the model writes it.</summary>
    public string Format => Model?.Format ?? format;

    readonly string format = "";

    /// <summary>For each row the code of its value.</summary>
    public int[] Codes => (content ?? Load()).Codes;

    /// <summary>The value of each code; the first is the blank.</summary>
    public ModelValue[] Values => (content ?? Load()).Values;

    readonly Collation collation;
    Content? content;
    int[]? ranks;
    int[]? starts, places;
    long[]? wholes;
    double[]? numbers;
    Dictionary<ModelValue, int>? codes;
    bool? unique;

    /// <summary>What a column holds, read when somebody asks for it: a file keeps its columns packed until then.</summary>
    /// <param name="Data">The values as the model keeps them.</param>
    sealed record Content(int[] Codes, ModelValue[] Values, ModelData Data);

    /// <summary>A column of the model.</summary>
    public ColumnStore(TableStore table, int index, ModelColumn model)
    {
        (Table, Index, Name, Model, Type) = (table, index, model.Name, model, DaxTypes.Of(model.Type));
        collation = table.Model.Collation;
    }

    /// <summary>A column a query defines.</summary>
    public ColumnStore(TableStore table, int index, string name, ModelData data, string format = "")
    {
        (Table, Index, Name, Type, this.format) = (table, index, name, DaxTypes.Of(data.Type), format);
        collation = table.Model.Collation;
        content = Read(data);
    }

    /// <summary>The same column in a table that was read again, with what was worked out from its values.</summary>
    public ColumnStore(TableStore table, int index, ColumnStore same)
    {
        (Table, Index, Name, Model, Type, collation) = (table, index, same.Model?.Name ?? same.Name, same.Model, same.Type, same.collation);
        (content, ranks, starts, places) = (same.content, same.ranks, same.starts, same.places);
        (wholes, numbers, codes, unique, calendar) = (same.wholes, same.numbers, same.codes, same.unique, same.calendar);
    }

    /// <summary>Whether it stands for a column of the model whose values are those it had.</summary>
    public bool IsOf(ModelColumn column) => ReferenceEquals(Model, column) && Type == DaxTypes.Of(column.Type) && (content == null || ReferenceEquals(content.Data, column.LoadedData));

    Content Load()
    {
        // The model reads a column of a file once, for whoever comes first.
        lock (Table.Model.Model.StoreLock)
            return content ??= Read(Model!.Data);
    }

    Content Read(ModelData data)
    {
        var (codes, values) = (data.CodeArray, data.DistinctArray);
        // Texts lose the blanks behind them when they come into a model (measured: "a " is "a" there).
        if (data.Type == ModelType.Text && Array.Exists(values, v => v.Kind == ModelValue.TextKind && v.Text.EndsWith(' ')))
            values = Array.ConvertAll(values, v => v.Kind == ModelValue.TextKind && v.Text.EndsWith(' ') ? ModelValue.Of(v.Text.TrimEnd(' ')) : v);
        // Of numbers only zero can be written in two ways, with a sign and without.
        if (data.Type == ModelType.Text || data.Type is ModelType.DecimalNumber or ModelType.Date && Array.Exists(values, v => v.Whole == long.MinValue))
            (codes, values, this.codes) = Merged(codes, values, collation);
        return new Content(codes, values, data);
    }

    /// <summary>
    /// Values that are one to the model get one code, and the spelling that came first stands for all: of "apple" and "Apple" one is shown
    /// (measured).
    /// </summary>
    static (int[], ModelValue[], Dictionary<ModelValue, int>) Merged(int[] codes, ModelValue[] values, Collation collation)
    {
        var known = new Dictionary<ModelValue, int>(values.Length, collation);
        int[]? changed = null;
        for (var code = 1; code < values.Length; code++)
        {
            if (known.TryAdd(values[code], known.Count + 1) && changed == null)
                continue;
            changed ??= Enumerable.Range(0, values.Length).ToArray();
            changed[code] = known[values[code]];
        }
        if (changed == null)
            return (codes, values, known);
        var one = new ModelValue[known.Count + 1];
        foreach (var (value, code) in known)
            one[code] = value;
        var merged = new int[codes.Length];
        for (var row = 0; row < merged.Length; row++)
            merged[row] = changed[codes[row]];
        return (merged, one, known);
    }

    /// <summary>The code of a row; of the row for keys without partner, which stands after the last, the blank's.</summary>
    public int Code(int row)
    {
        var codes = Codes;
        return (uint)row < (uint)codes.Length ? codes[row] : 0;
    }

    public ModelValue Value(int row) => Values[Code(row)];

    /// <summary>The code of a value of the column's type; -1 where no row has it.</summary>
    public int Find(in ModelValue value)
    {
        if (value.IsBlank)
            return 0;
        var values = Values;
        if (codes == null)
        {
            var found = new Dictionary<ModelValue, int>(values.Length, collation);
            for (var code = 1; code < values.Length; code++)
                found.TryAdd(values[code], code);
            codes = found;
        }
        return codes.TryGetValue(value, out var place) ? place : -1;
    }

    /// <summary>For each code its place in the order of the values.</summary>
    public int[] Ranks
    {
        get
        {
            if (ranks != null)
                return ranks;
            var values = Values;
            var order = new int[values.Length];
            for (var i = 0; i < order.Length; i++)
                order[i] = i;
            Array.Sort(order, (a, b) => collation.Compare(values[a], values[b]));
            var places = new int[order.Length];
            var rank = 0;
            for (var i = 0; i < order.Length; i++)
            {
                if (i > 0 && collation.Compare(values[order[i - 1]], values[order[i]]) != 0)
                    rank = i;
                places[order[i]] = rank;
            }
            return ranks = places;
        }
    }

    /// <summary>The rows of each code, one code's after the other's: those of a code start at <see cref="Starts"/>.</summary>
    public int[] Places
    {
        get
        {
            if (places == null)
                Invert();
            return places;
        }
    }

    /// <summary>Where the rows of a code start in <see cref="Places"/>; the next one's start is their end.</summary>
    public int[] Starts
    {
        get
        {
            if (starts == null)
                Invert();
            return starts;
        }
    }

    [MemberNotNull(nameof(starts), nameof(places))]
    void Invert()
    {
        var codes = Codes;
        var first = new int[Values.Length + 1];
        foreach (var code in codes)
            first[code + 1]++;
        for (var i = 1; i < first.Length; i++)
            first[i] += first[i - 1];
        var next = first.AsSpan(0, first.Length - 1).ToArray();
        var rows = new int[codes.Length];
        for (var row = 0; row < codes.Length; row++)
            rows[next[codes[row]]++] = row;
        (places, starts) = (rows, first);
    }

    /// <summary>The rows of a code, in their order.</summary>
    public ReadOnlySpan<int> RowsOf(int code) => Places.AsSpan(Starts[code], Starts[code + 1] - Starts[code]);

    /// <summary>How many rows have a code.</summary>
    public int CountOf(int code) => Starts[code + 1] - Starts[code];

    /// <summary>For each code its value as a floating-point number.</summary>
    public double[] Numbers
    {
        get
        {
            if (numbers != null)
                return numbers;
            var values = Values;
            var all = new double[values.Length];
            for (var i = 0; i < all.Length; i++)
                all[i] = values[i].Number;
            return numbers = all;
        }
    }

    /// <summary>For each code its whole number, or the ten thousandths of its amount of money.</summary>
    public long[] Wholes
    {
        get
        {
            if (wholes != null)
                return wholes;
            var values = Values;
            var all = new long[values.Length];
            for (var i = 0; i < all.Length; i++)
                all[i] = values[i].Whole;
            return wholes = all;
        }
    }

    /// <summary>The different moments of a column of dates in their order, without the blank, and the code of each.</summary>
    public (double[] Days, int[] Codes) Calendar
    {
        get
        {
            if (calendar is { } known)
                return known;
            // A value without rows is no day of the column any more.
            var there = Enumerable.Range(1, Math.Max(Values.Length - 1, 0)).Where(code => CountOf(code) > 0).ToArray();
            var days = Array.ConvertAll(there, code => Values[code].Number);
            Array.Sort(days, there);
            calendar = (days, there);
            return (days, there);
        }
    }

    (double[], int[])? calendar;

    /// <summary>Whether it holds the days of a table of dates: one that is marked so, or that rows of other tables belong to by their day.</summary>
    public bool IsDateKey => Type == DaxType.Date && (Table.Table?.DateColumn is { } marked && marked == Model || Table.Downs.Exists(r => ReferenceEquals(r.To, this)));

    /// <summary>Whether no two rows have one value, so that the value names the row.</summary>
    public bool IsKey
    {
        get
        {
            unique ??= Values.Length >= Codes.Length && !HasTwins();
            return unique.Value;
        }
    }

    bool HasTwins()
    {
        var seen = new bool[Values.Length];
        foreach (var code in Codes)
        {
            if (seen[code])
                return true;
            seen[code] = true;
        }
        return false;
    }

    public override string ToString() => DaxLexer.Table(Table.Name) + DaxLexer.Bracket(Name);
}
