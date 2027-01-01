namespace FreeSlate.Vba;

/// <summary>
/// The arguments a member of the host is called with, in the order of its signature, and the machine that calls. An argument given
/// by name stands at its parameter's place. One that was left out has the value the signature names for it or is
/// <see cref="VbaValue.Missing"/>. The arguments for a ParamArray stand one by one at the end.
/// </summary>
public readonly struct VbaArguments
{
    readonly VbaMachine? machine;
    readonly VbaValue[] values;
    readonly int start;

    internal VbaArguments(VbaMachine? machine, VbaValue[] values, int start, int count) => (this.machine, this.values, this.start, Count) = (machine, values, start, count);

    /// <summary>Arguments a program of C# gives: a member can be called with them without a program in VBA.</summary>
    public VbaArguments(params VbaValue[] values) : this(null, values, 0, values.Length)
    {
    }

    /// <summary>How many there are, the parameters left out counted too as far as the signature goes.</summary>
    public int Count { get; }

    /// <summary>The argument at a place, from 0; Missing where none was given.</summary>
    public VbaValue this[int index]
    {
        get
        {
            if ((uint)index >= (uint)Count)
                return VbaValue.Missing;
            ref readonly var value = ref values[start + index];
            return value.kind == VbaKind.Reference ? ByReference.Load(value) : value;
        }
    }

    /// <summary>Whether an argument was given, or the signature names a value for it.</summary>
    public bool Has(int index) => (uint)index < (uint)Count && !this[index].IsMissing;

    /// <summary>
    /// Whether an argument was left out between others in a call that names none of them. Visual Basic gives an object of Office the value its library names for the
    /// parameter then, and nothing where the call names its arguments (measured with BorderAround: "1, 2, , 255" has the automatic color, "1, 2, Color:=255" is red).
    /// </summary>
    internal bool IsSkipped(int index) => (uint)index < (uint)Count && this[index].IsSkipped;

    /// <summary>Gives the variable that was given for a ByRef parameter a value; nothing happens where the argument was no variable.</summary>
    public void Set(int index, VbaValue value)
    {
        if ((uint)index >= (uint)Count)
            return;
        ref var place = ref values[start + index];
        if (place.kind == VbaKind.Reference)
            ByReference.Store(place, value);
        else
            place = value;
    }

    /// <summary>An argument that is an object of a class of the host's; null for Nothing and where none was given.</summary>
    /// <exception cref="VbaException">Error 13: it is something else.</exception>
    public T? Object<T>(int index) where T : class
    {
        var value = this[index];
        return value.IsMissing || value.IsNothing ? null : value.As<T>() ?? throw VbaErrors.Mismatch();
    }

    /// <summary>All of them, from a place on.</summary>
    public VbaValue[] From(int index)
    {
        var rest = new VbaValue[Math.Max(0, Count - index)];
        for (var i = 0; i < rest.Length; i++)
            rest[i] = this[index + i];
        return rest;
    }

    /// <summary>The machine that runs the program: to call its procedures, to raise its events.</summary>
    /// <exception cref="InvalidOperationException">The member was called by no program.</exception>
    public VbaMachine Machine => machine ?? throw new InvalidOperationException("No program in VBA called the member.");

    /// <summary>What the program that runs may do beyond the workbook; one that allows nothing where none calls.</summary>
    public IVbaHost Host => machine?.Host ?? VbaNoHost.Instance;

    /// <summary>The language of the numbers, dates and texts of the program.</summary>
    internal VbaRegion Region => machine?.Region ?? VbaRegion.Current;

    internal VbaMachine? Caller => machine;

    /// <summary>The arguments without so many at the end.</summary>
    internal VbaArguments Without(int last) => new(machine, values, start, Count - last);

    /// <summary>A place in the arguments as the program gave it, a variable not read.</summary>
    internal ref VbaValue Raw(int index) => ref values[start + index];
}
