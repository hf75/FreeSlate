using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Mashup;

/// <summary>What a function of the library does with the arguments of a call.</summary>
delegate MValue LibraryCode(Call call);

/// <summary>
/// The functions, types and other values that formulas find by name. Each group has a file of its own with a method that
/// adds its members; <see cref="Groups"/> names them all.
/// </summary>
static class Library
{
    /// <summary>The groups, in the order they are added.</summary>
    static readonly Action<LibraryBuilder>[] Groups = [MissingLibrary.Add, LanguageLibrary.Add, ValueLibrary.Add, TypeLibrary.Add, RecordLibrary.Add, TextLibrary.Add, TextFunctionLibrary.Add, NumberLibrary.Add, ListLibrary.Add, DateLibrary.Add, BinaryLibrary.Add, BinaryFormatLibrary.Add, JsonLibrary.Add, SurroundingsLibrary.Add, GeographyLibrary.Add, ViewLibrary.Add, TableLibrary.Add, SourceLibrary.Add];

    static readonly LibraryBuilder Members = Build();

    static LibraryBuilder Build()
    {
        var members = new LibraryBuilder();
        foreach (var add in Groups)
            add(members);
        return members;
    }

    /// <summary>A member of the library; null where it has none of the name.</summary>
    public static MValue? Find(MashupEngine engine, string name) => Members.Find(engine, name);

    /// <summary>All members whose names need no number sign, in a record.</summary>
    public static MRecord Record(MashupEngine engine)
    {
        string[] names = [.. Members.Names.Where(n => !n.StartsWith('#')).Order(StringComparer.Ordinal)];
        return new MRecord(MKeys.Unique(names), [.. names.Select(n => MDelayed.Of(() => engine.Named(n)!.Value))], null);
    }
}

/// <summary>Collects the members of the library.</summary>
sealed class LibraryBuilder
{
    readonly Dictionary<string, Func<MashupEngine, string, MValue>> members = new(StringComparer.Ordinal);

    public IEnumerable<string> Names => members.Keys;

    public MValue? Find(MashupEngine engine, string name) => members.TryGetValue(name, out var member) ? member(engine, name) : null;

    /// <summary>A function.</summary>
    /// <param name="name">Its name.</param>
    /// <param name="signature">Its parameters and result as M writes them: "(list as list, optional precision as nullable number) as any".</param>
    /// <param name="code">What it does. The number of arguments and their kinds were checked before; one left out is null.</param>
    public void Function(string name, [StringSyntax("M")] string signature, LibraryCode code)
    {
        functions[name] = (signature, code);
        members[name] = (engine, called) => new LibraryFunction(engine, called, new Lazy<MFunctionType>(() => Signature(signature), LazyThreadSafetyMode.None), code);
    }

    readonly Dictionary<string, (string Signature, LibraryCode Code)> functions = new(StringComparer.Ordinal);

    /// <summary>Puts other code around that of a function that was added before.</summary>
    public void Around(string name, Func<LibraryCode, LibraryCode> around) => Function(name, functions[name].Signature, around(functions[name].Code));

    /// <summary>A value that is always the same: a type, a constant.</summary>
    public void Value(string name, MValue value) => members[name] = (_, _) => value;

    /// <summary>A value that depends on the run.</summary>
    public void Value(string name, Func<MashupEngine, MValue> value) => members[name] = (engine, _) => value(engine);

    /// <summary>A function of the library that is not made yet: its name means something, a call of it is an error that says so.</summary>
    public void Missing(string name, string signature) =>
        Function(name, signature, _ => throw MException.Expression($"The function {name} is not there yet.", MText.Of(name)));

    /// <summary>Names of numbers that stand for a choice, counted from 0 (JoinKind.Inner is 0), and the type they are named after.</summary>
    public void Choices(string group, params ReadOnlySpan<string> names)
    {
        Value(group + ".Type", MType.Number);
        for (var i = 0; i < names.Length; i++)
            Value($"{group}.{names[i]}", MNumber.Of(i));
    }

    /// <summary>The same where the numbers do not count on.</summary>
    public void Choices(string group, params ReadOnlySpan<(string Name, int Number)> choices)
    {
        Value(group + ".Type", MType.Number);
        foreach (var (name, number) in choices)
            Value($"{group}.{name}", MNumber.Of(number));
    }

    /// <summary>A type as a formula would write it behind the word type.</summary>
    internal static MType Type(string text) => new SignatureReader(text).Type();

    internal static MFunctionType Signature(string text) => new SignatureReader("function " + text).Type() as MFunctionType ?? throw new FormatException($"\"{text}\" is no signature.");
}

/// <summary>A function of the library.</summary>
sealed class LibraryFunction(MashupEngine engine, string name, Lazy<MFunctionType> signature, LibraryCode code) : MFunction
{
    /// <summary>The name it has in the library.</summary>
    public string Name => name;

    public override MFunctionType Signature => signature.Value;

    /// <summary>One function for all engines and all its copies.</summary>
    internal override object Identity => code;

    internal override Reading? Reads => Reading.Whole;

    /// <summary>Another function of the same library.</summary>
    public MValue Other(string name) => Library.Find(engine, name)!;

    public override MValue Invoke(params MValue[] arguments) => code(new Call(engine, name, Checked(arguments)));
}

/// <summary>A call of a function of the library: the arguments, one for each parameter, and the engine that calls.</summary>
readonly struct Call(MashupEngine engine, string name, MValue[] arguments)
{
    public MashupEngine Engine => engine;

    /// <summary>The name of the function that was called.</summary>
    public string Function => name;

    public MValue[] Arguments => arguments;

    /// <summary>The function that was called.</summary>
    public MValue Self => Library.Find(engine, name)!;

    public MValue this[int parameter] => arguments[parameter];

    /// <summary>Whether an argument is there and not null.</summary>
    public bool Has(int parameter) => !arguments[parameter].IsNull;

    public string Text(int parameter) => ((MText)arguments[parameter]).Text;

    public string? TextOrNull(int parameter) => (arguments[parameter] as MText)?.Text;

    public double Number(int parameter) => ((MNumber)arguments[parameter]).Double;

    public double Number(int parameter, double other) => arguments[parameter] is MNumber number ? number.Double : other;

    public bool Logical(int parameter, bool other = false) => arguments[parameter] is MLogical logical ? logical.IsTrue : other;

    public MList List(int parameter) => (MList)arguments[parameter];

    public MRecord Record(int parameter) => (MRecord)arguments[parameter];

    public MTable Table(int parameter) => (MTable)arguments[parameter];

    public MType Type(int parameter) => (MType)arguments[parameter];

    public MFunction Callback(int parameter) => (MFunction)arguments[parameter];

    public byte[] Bytes(int parameter) => ((MBinary)arguments[parameter]).Bytes;

    /// <summary>A whole number of 32 bits; an error for any other.</summary>
    public int Whole(int parameter) => Whole(arguments[parameter]);

    public int Whole(int parameter, int other) => arguments[parameter].IsNull ? other : Whole(arguments[parameter]);

    public static int Whole(MValue value)
    {
        if (value is not MNumber number)
            throw MException.NotOfType(value, MType.Number);
        return number.TryWhole(out var whole) && whole is >= int.MinValue and <= int.MaxValue ? (int)whole : throw MException.Expression("The number is no whole one of 32 bits.", value);
    }

    /// <summary>The region an argument names; that of the run where it is left out.</summary>
    public MCulture Culture(int parameter) =>
        arguments[parameter] is MText text ? MCulture.Find(text.Text) ?? throw MException.Format($"There is no region \"{text.Text}\".", text) : engine.Culture;

    /// <summary>The same for functions that take the region of the run in place of one that does not exist, as those do that write numbers and dates by a format.</summary>
    public MCulture CultureOrUsual(int parameter) => arguments[parameter] is MText text && MCulture.Find(text.Text) is { } named ? named : engine.Culture;
}
