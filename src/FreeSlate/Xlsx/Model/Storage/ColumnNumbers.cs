using System.Runtime.InteropServices;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The numbers a column of a file keeps instead of its values (its data ids). 2 stands for a blank, the values begin with 3: either places in a
/// dictionary, a file with each distinct value once ([MS-XLDM] 2.3.2), or numbers that give the values by adding and dividing (2.3.1.3).
/// </summary>
sealed class ColumnNumbers
{
    /// <summary>The number of a blank and that of the first value.</summary>
    public const int Blank = 2, First = 3;

    readonly ModelValue[]? words;

    // Where there is no dictionary: (number + start) / parts, from whole numbers or floating-point ones.
    readonly double start, parts;
    readonly bool whole;

    ColumnNumbers(ModelType type, int[] rows, ModelValue[] words) => (Type, Rows, this.words, Last) = (type, rows, words, Blank + words.Length);

    ColumnNumbers(ModelType type, int[] rows, double start, double parts, bool whole)
    {
        (Type, Rows, this.start, this.parts, this.whole) = (type, rows, start, parts, whole);
        Last = Blank;
        foreach (var number in rows)
            Last = Math.Max(Last, number);
    }

    public ModelType Type { get; }

    /// <summary>For each row the number of its value.</summary>
    public int[] Rows { get; }

    /// <summary>The greatest number a value has.</summary>
    public int Last { get; }

    /// <summary>The values from the number 3 on; null for a column without a dictionary.</summary>
    public ModelValue[]? Words => words;

    /// <summary>The value of a number.</summary>
    public ModelValue this[int number] => number == Blank ? ModelValue.Blank
        : words != null ? words[number - First]
        : whole && parts == 1 ? Dictionaries.Value(Type, number + (long)start) : Dictionaries.Value(Type, (number + start) / parts);

    /// <summary>Reads the numbers of a column, and its dictionary if it has one.</summary>
    /// <param name="column">What the description of the table says of the column.</param>
    /// <param name="file">Gives the files of the table by name.</param>
    /// <exception cref="InvalidDataException">A file is missing or damaged.</exception>
    public static ColumnNumbers Read(ModelType type, StorageObject column, Func<string, BackupFile?> file)
    {
        var rows = Codes(column, file);
        if (rows.Length == 0)
            return new ColumnNumbers(type, [], []);
        var dictionary = column.DataObjects.LastOrDefault(d => d.Type.Contains("DataDictionary", StringComparison.Ordinal));
        if (dictionary == null)
            throw new InvalidDataException($"The column {column.Name} of the data model says nothing about its values.");
        ColumnNumbers numbers;
        if (dictionary.Type.StartsWith("XMValueDataDictionary", StringComparison.Ordinal))
        {
            // A BaseId of -53 and a Magnitude of 1.E2 make -0.5 of 3.
            numbers = new ColumnNumbers(type, rows, dictionary.Real("BaseId"), dictionary.Real("Magnitude"), dictionary.Type.EndsWith("<XM_Long>", StringComparison.Ordinal));
            if (numbers.parts == 0)
                throw new InvalidDataException($"The column {column.Name} of the data model divides its values by zero.");
        }
        else if (dictionary.Name.Length == 0)
        {
            // A column with nothing but blanks has a dictionary without a file.
            numbers = new ColumnNumbers(type, rows, []);
        }
        else
        {
            var words = file(dictionary.Name) ?? throw new InvalidDataException($"The dictionary of the column {column.Name} of the data model is missing.");
            numbers = new ColumnNumbers(type, rows, Dictionaries.Read(type, words.Bytes(), dictionary));
        }
        foreach (var number in rows)
        {
            if (number < Blank || number > numbers.Last)
                throw new InvalidDataException($"The column {column.Name} of the data model is damaged: a row has a value the dictionary does not.");
        }
        return numbers;
    }

    /// <summary>The numbers of a column alone, one for each row.</summary>
    /// <exception cref="InvalidDataException">The file is missing or damaged.</exception>
    public static int[] Codes(StorageObject column, Func<string, BackupFile?> file)
    {
        var segments = column.Collection("Segments");
        if (Segments.Rows(segments) == 0)
            return [];
        return column.DataObjects.FirstOrDefault(d => d.Type == "XMRawColumnPartitionDataObject") is { } partition && file(partition.Name) is { } values
            ? Segments.Read(values.Bytes(), segments)
            : throw new InvalidDataException($"The values of the column {column.Name} of the data model are missing.");
    }

    /// <summary>The values as the model keeps them: those left out that no row has any longer.</summary>
    public ModelData ToData()
    {
        var codes = new int[Rows.Length];
        var distinct = new List<ModelValue> { ModelValue.Blank };
        if (words == null)
        {
            // The distinct values in the order in which they come first.
            var places = new Dictionary<int, int>();
            int last = Blank, place = 0;
            for (var row = 0; row < codes.Length; row++)
            {
                if (Rows[row] != last)
                {
                    last = Rows[row];
                    if (last == Blank)
                        place = 0;
                    else if (!places.TryGetValue(last, out place))
                    {
                        places.Add(last, place = distinct.Count);
                        distinct.Add(this[last]);
                    }
                }
                codes[row] = place;
            }
        }
        else
        {
            var places = new int[words.Length + 1];
            foreach (var number in Rows)
                places[number - Blank] = 1;
            places[0] = 0;
            for (var word = 1; word < places.Length; word++)
            {
                if (places[word] == 0)
                    continue;
                places[word] = distinct.Count;
                distinct.Add(words[word - 1]);
            }
            for (var row = 0; row < codes.Length; row++)
                codes[row] = places[Rows[row] - Blank];
        }
        return ModelData.From(Type, codes, [.. distinct]);
    }

    /// <summary>
    /// Numbers the values of a column for a new file, all with a dictionary: each value a row has gets one number, those the engine takes for one
    /// value the same ("abc" and "ABC", which become the one that comes first).
    /// </summary>
    /// <param name="loading">Whether the engine would load the values, which takes the blanks at their end from texts.</param>
    public static ColumnNumbers Of(ModelData data, bool loading = false)
    {
        var distinct = data.Distinct;
        var codes = data.Codes;
        var numbers = new int[distinct.Length];
        foreach (var code in codes)
            numbers[code] = Blank;
        var words = new List<ModelValue>(distinct.Length);
        var known = new Dictionary<ModelValue, int>(distinct.Length);
        for (var place = 1; place < numbers.Length; place++)
        {
            if (numbers[place] == 0)
                continue;
            var (value, key) = Kept(distinct[place], loading);
            ref var number = ref CollectionsMarshal.GetValueRefOrAddDefault(known, key, out var exists);
            if (!exists)
            {
                number = First + words.Count;
                words.Add(value);
            }
            numbers[place] = number;
        }
        var rows = new int[codes.Length];
        for (var row = 0; row < rows.Length; row++)
            rows[row] = numbers[codes[row]];
        return new ColumnNumbers(data.Type, rows, [.. words]);
    }

    /// <summary>A value as the engine keeps it, and what it has in common with those it takes for the same: zero is one value, whatever its sign.</summary>
    public static (ModelValue Value, ModelValue Key) Kept(ModelValue value, bool loading = false)
    {
        switch (value.Type)
        {
            case ModelType.Text:
                var text = loading ? ModelTexts.Kept(value.Text) : value.Text;
                return (loading ? ModelValue.Of(text) : value, ModelValue.Of(ModelTexts.Key(text)));
            case ModelType.DecimalNumber when value.Number == 0:
                value = ModelValue.Of(0.0);
                break;
            case ModelType.Date when value.Number == 0:
                value = ModelValue.OfDate(0);
                break;
        }
        return (value, value);
    }

    /// <summary>What a value has in common with those the engine takes for the same; a blank is only like a blank.</summary>
    public static ModelValue Key(ModelValue value) => value.IsBlank ? value : Kept(value).Key;

    /// <summary>The numbers the rows have, each once, in the order of their values: a blank first, numbers by their size, texts as the language orders them.</summary>
    public int[] Sorted(Comparison<string> texts)
    {
        var used = new bool[Last + 1];
        foreach (var number in Rows)
            used[number] = true;
        var numbers = new List<int>();
        for (var number = Blank; number <= Last; number++)
        {
            if (used[number])
                numbers.Add(number);
        }
        var sorted = numbers.ToArray();
        var values = new ModelValue[sorted.Length];
        for (var i = 0; i < sorted.Length; i++)
            values[i] = this[sorted[i]];
        Array.Sort(values, sorted, Comparer<ModelValue>.Create((a, b) => Compare(a, b, texts)));
        return sorted;
    }

    /// <summary>The order of two values of a type; a blank comes first.</summary>
    public static int Compare(ModelValue a, ModelValue b, Comparison<string> texts)
    {
        if (a.IsBlank || b.IsBlank)
            return b.IsBlank.CompareTo(a.IsBlank);
        return a.Type switch
        {
            ModelType.Text => texts(a.Text, b.Text),
            // What is no number comes last (measured: questions/model/types).
            ModelType.DecimalNumber or ModelType.Date => double.IsNaN(a.Number) || double.IsNaN(b.Number) ? double.IsNaN(a.Number).CompareTo(double.IsNaN(b.Number)) : a.Number.CompareTo(b.Number),
            // Bytes stand in the order of the text of Base64 they are kept as.
            ModelType.Binary => string.CompareOrdinal(Convert.ToBase64String(a.Bytes), Convert.ToBase64String(b.Bytes)),
            _ => a.Whole.CompareTo(b.Whole),
        };
    }
}
