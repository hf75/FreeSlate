namespace FreeSlate.Xlsx.Rich;

/// <summary>Makes the rich values a program puts into cells: their keys and items as files hold them.</summary>
static class RichMaker
{
    public static RichValue Make(string type, CellValue? basic, string? text, RichField[] fields, string? icon)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        List<(string Name, string Type, object Item)> keys = [];
        List<(string Name, object Item)> flags = [], formats = [];
        foreach (var field in fields)
        {
            ArgumentNullException.ThrowIfNull(field, nameof(fields));
            if (field.Name is not { Length: > 0 and <= 255 } name)
                throw new ArgumentException("The name of a field has 1 to 255 characters.", nameof(fields));
            if (name[0] is '_' or '%' or '^')
                throw new ArgumentException($"'{name}' cannot be the name of a field: names that begin with {name[0]} are Excel's own.", nameof(fields));
            if (!names.Add(name))
                throw new ArgumentException($"There are two fields called {name}.", nameof(fields));
            var item = Item(field.Value);
            keys.Add((name, TypeOf(item), item));
            List<(string, object)> own = [];
            if (!field.InFormulas)
                own.Add(("ShowInDotNotation", false));
            if (!field.InLists)
                own.Add(("ShowInAutoComplete", false));
            if (!field.OnCard)
                own.Add(("ShowInCardView", false));
            if (own.Count > 0)
                flags.Add((name, Bag(own)));
            if (field.NumberFormat is { } format)
            {
                if (!Formats.NumberFormat.TryParse(format, out _))
                    throw new FormatException($"'{format}' is no number format.");
                if (item is double)
                    formats.Add((name, new RichStyle(format, format)));
            }
        }
        if (fields.Length > 1)
            keys.Add((RichStructure.Display, "spb", Bag([("^Order", fields.Select(object (f) => f.Name).ToArray())])));
        if (text != null)
            keys.Add((RichStructure.DisplayString, "s", text));
        if (flags.Count > 0)
            keys.Add((RichStructure.Flags, "spb", Bag(flags)));
        if (formats.Count > 0)
            keys.Add((RichStructure.Format, "spb", Bag(formats)));
        if (icon is { Length: > 0 })
            keys.Add((RichStructure.Icon, "s", icon));
        // In Excel's order: what says how the value is shown first, then the fields by their names.
        keys.Sort((a, b) => (a.Name[0] == '_') != (b.Name[0] == '_') ? a.Name[0] == '_' ? -1 : 1 : string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
        return Checked(new RichValue(new RichStructure(type, [.. keys.Select(k => new RichKey(k.Name, k.Type))]), [.. keys.Select(k => k.Item)], basic));
    }

    static PropertyBag Bag(List<(string Name, object Item)> entries) => new([.. entries.Select(e => e.Name)], [.. entries.Select(e => e.Item)]);

    /// <summary>A value of a cell as an item of a rich value; the errors older versions of Excel do not know are rich values themselves.</summary>
    public static object Item(CellValue value) => value.Rich is { } rich ? rich : value.Kind switch
    {
        ValueKind.Number => value.Number,
        ValueKind.Logical => value.Logical,
        ValueKind.Error => IsPlain(value.Error) ? value.Error : Error(value.Error),
        _ => value.Text,
    };

    /// <summary>Whether an error is one a file can write as the value of a field: Excel refuses files with others there (measured, #SPILL!, #CALC!, #FIELD! and #BUSY!).</summary>
    public static bool IsPlain(CellError error) => error is CellError.Null or CellError.DivisionByZero or CellError.Value or CellError.Reference or CellError.Name or CellError.Number
        or CellError.NotAvailable or CellError.GettingData;

    /// <summary>An error as a rich value.</summary>
    public static RichValue Error(CellError error) => new(RichStructure.Error, [(double)ErrorTypeOf(error), 0.0], CellValue.From(error));

    /// <summary>An error with Excel's number for what is behind it (subType).</summary>
    public static RichValue Error(CellError error, int behind) => new(RichStructure.Error, [(double)ErrorTypeOf(error), (double)behind], CellValue.From(error));

    /// <summary>#VALUE! for a function made by LAMBDA that is called with too many or too few values, with the place of the argument it is (measured).</summary>
    public static RichValue Miscalled(int argument) => new(RichStructure.ArgumentError, [(double)ErrorTypeOf(CellError.Value), (double)argument, 19.0], CellValue.From(CellError.Value));

    /// <summary>#VALUE! as IMAGE gives it for an address it does not take or finds no picture at, and for sizes that say nothing (measured).</summary>
    public static readonly RichValue NoPicture = Error(CellError.Value, 10);

    /// <summary>#BLOCKED! as IMAGE gives it for an address that begins with http:// (measured).</summary>
    public static readonly RichValue Blocked = Error(CellError.Blocked, 13);

    /// <summary>#BLOCKED! as a link to another program (DDE) gives it that may not start it (measured).</summary>
    public static readonly RichValue NoProgram = Error(CellError.Blocked, 38);

    /// <summary>#PYTHON!: code of a cell that failed. Excel shows the word for the numbers 1 to 5 of what is behind it, and #UNKNOWN! for others (measured).</summary>
    public static readonly RichValue PythonError = Error((CellError)0x37, 1);

    /// <summary>An object of Python a cell keeps: what it says of itself, its type and the name of its class, and what formulas take it for.</summary>
    public static RichValue Python(string text, string type, string typeName, CellValue? value)
    {
        if (value is not { Kind: ValueKind.Number or ValueKind.Text or ValueKind.Logical } basic)
            return new RichValue(RichStructure.PythonObject, [text, type, typeName]);
        object item = basic.Kind switch { ValueKind.Number => basic.Number, ValueKind.Logical => basic.Logical, _ => basic.Text };
        return new RichValue(new RichStructure(RichStructure.PythonType, [.. RichStructure.PythonObject.Keys, new RichKey(RichStructure.PythonBasic, TypeOf(item))]), [text, type, typeName, item], basic);
    }

    /// <summary>What the key CalcOrigin says of a picture ([MS-XLSX], ST_CalcOrigin): that a formula made it, or that it is the value of its cell itself.</summary>
    public const int ByFormula = 1, Standalone = 5;

    /// <summary>A picture the workbook keeps as the value of a cell; what names its file is written by the picture itself (see RichParts.Writer).</summary>
    public static RichValue FromFile(CellPicture picture, int origin = Standalone) => picture.Description.Length > 0
        ? new RichValue(RichStructure.DescribedPicture, [0.0, (double)origin, picture.Description], null, picture)
        : new RichValue(RichStructure.LocalPicture, [0.0, (double)origin], null, picture);

    /// <summary>A picture from the web as the value of a cell, with the keys in the order Excel writes them and none for what is not said.</summary>
    public static RichValue FromWeb(CellPicture picture, int origin)
    {
        List<(string Name, string Type, object Item)> keys =
            [(RichStructure.WebImage, "i", 0.0), (RichStructure.CalcOrigin, "i", (double)origin), (RichStructure.Computed, "b", false)];
        if (picture.Height is { } height)
            keys.Add((RichStructure.ImageHeight, "d", height));
        keys.Add((RichStructure.Sizing, "i", (double)(int)picture.Sizing));
        if (picture.Width is { } width)
            keys.Add((RichStructure.ImageWidth, "d", width));
        if (picture.Description.Length > 0)
            keys.Add((RichStructure.Description, "s", picture.Description));
        return new RichValue(new RichStructure(RichStructure.WebImageType, [.. keys.Select(k => new RichKey(k.Name, k.Type))]), [.. keys.Select(k => k.Item)], null, picture);
    }

    /// <summary>The number files give an error value (errorType): from #SPILL! on Excel's own code less 37 (measured).</summary>
    public static int ErrorTypeOf(CellError error) => error switch
    {
        CellError.Value => 2,
        CellError.Reference => 3,
        CellError.Name => 4,
        CellError.NotAvailable => 6,
        _ => (int)error - 37,
    };

    /// <summary>
    /// The error a rich value's errorType stands for (measured with Excel 16.0.20625: one less than what ERROR.TYPE
    /// answers; from 8 on Excel's own code less 37). Types Excel shows as plain #VALUE! are none of ours.
    /// </summary>
    public static CellError? ErrorOf(int type) => type switch
    {
        2 => CellError.Value,
        3 => CellError.Reference,
        4 => CellError.Name,
        6 => CellError.NotAvailable,
        >= 8 and <= 16 or 18 or 19 => (CellError)(type + 37),
        _ => null,
    };

    /// <summary>The type of a key whose items are like this one.</summary>
    public static string TypeOf(object item) => item switch
    {
        string => "s",
        bool => "b",
        CellError => "e",
        RichValue => "r",
        RichArray => "a",
        PropertyBag => "spb",
        long => "i",
        _ => "d",
    };

    /// <summary>A value that is not deeper than files can have them here.</summary>
    public static RichValue Checked(RichValue value) => value.Depth <= RichValue.Deepest ? value
        : throw new ArgumentException($"A rich value has at most {RichValue.Deepest} levels of values within values.");
}

/// <summary>Compares rich values as Excel does: by what they are and what their fields hold, not by how they are shown.</summary>
static class RichComparer
{
    /// <summary>The most items compared to say whether two values are the same: a file can lead to more by naming the same values again and again.</summary>
    const int Most = 1 << 20;

    public static bool Same(RichValue left, RichValue right)
    {
        var steps = 0;
        return Same(left, right, ref steps);
    }

    static bool Same(RichValue left, RichValue right, ref int steps)
    {
        if (ReferenceEquals(left, right))
            return true;
        if (left.Kind != right.Kind || left.TypeName != right.TypeName || left.GetHashCode() != right.GetHashCode() || !left.Basic.Plain.Equals(right.Basic.Plain))
            return false;
        if (left.Picture is { } picture)
            return picture.Same(right.Picture);
        var (count, others) = (0, 0);
        for (var i = 0; i < left.Items.Length; i++)
        {
            if (!Counts(left, i))
                continue;
            count++;
            if (++steps > Most || right.Structure.Find(left.Structure.Keys[i].Name) is not (>= 0 and var at) || at >= right.Items.Length || !Same(left.Items[i], right.Items[at], ref steps))
                return false;
        }
        for (var i = 0; i < right.Items.Length; i++)
            others += Counts(right, i) ? 1 : 0;
        return count == others;
    }

    static bool Same(object left, object right, ref int steps)
    {
        switch (left, right)
        {
            case (string a, string b): return string.Equals(a, b, StringComparison.Ordinal);
            case (RichValue a, RichValue b): return Same(a, b, ref steps);
            case (RichArray a, RichArray b):
                if (ReferenceEquals(a, b))
                    return true;
                if (a.Rows != b.Rows || a.Columns != b.Columns || a.Items.Length != b.Items.Length)
                    return false;
                for (var i = 0; i < a.Items.Length; i++)
                {
                    if (++steps > Most || !Same(a.Items[i], b.Items[i], ref steps))
                        return false;
                }
                return true;
            case (PropertyBag, PropertyBag): return true;
            default: return left.Equals(right);
        }
    }

    /// <summary>Whether a key counts for the comparison: the ones that say how a value is shown do not, nor does a second key of the same name.</summary>
    static bool Counts(RichValue value, int key) => value.Structure.Keys[key].Name is var name && !name.StartsWith('_') && value.Structure.Find(name) == key;

    public static int Hash(RichValue value)
    {
        var hash = value.TypeName.GetHashCode() ^ value.Basic.Plain.GetHashCode();
        if (value.Picture is { } picture)
            return hash ^ picture.Hash();
        // The order of the keys does not count.
        for (var i = 0; i < value.Items.Length; i++)
        {
            if (Counts(value, i))
                hash += HashCode.Combine(string.GetHashCode(value.Structure.Keys[i].Name, StringComparison.OrdinalIgnoreCase), Hash(value.Items[i]));
        }
        return hash;
    }

    static int Hash(object item)
    {
        switch (item)
        {
            case RichValue rich: return rich.GetHashCode();
            case RichArray array:
                if (array.Hash == 0)
                {
                    var hash = new HashCode();
                    hash.Add(array.Rows);
                    foreach (var one in array.Items)
                        hash.Add(Hash(one));
                    array.Hash = hash.ToHashCode() | 1;
                }
                return array.Hash;
            case PropertyBag: return 0;
            default: return item.GetHashCode();
        }
    }
}
