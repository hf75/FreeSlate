namespace FreeSlate.Mashup;

/// <summary>What the text of an expression says about it before it is worked out.</summary>
enum Meaning
{
    /// <summary>Nothing: it holds what Excel does not look into either.</summary>
    Unknown,

    /// <summary>It is the same whatever the function is given.</summary>
    Fixed,

    /// <summary>It is made of the argument or of fields of it.</summary>
    Made,

    /// <summary>It is the argument itself.</summary>
    Argument,
}

/// <summary>
/// What a function looks at of its argument, as far as its text tells. Excel does a step before the one that stands ahead of
/// it (rows are chosen before a join is made) only where it understands the step's function. It looks into comparisons,
/// operators, if, calls, functions a formula defines, and fields of the row; not into let and try, not into lists and records
/// made of fields, and not where the row is handed on as a whole (measured: questions/m/tables-steps.txt).
/// </summary>
sealed class Reading
{
    /// <summary>The names an expression sees within the function, each with what it means.</summary>
    /// <param name="parent">Those of the function around; null for the outermost, behind which everything is fixed.</param>
    /// <param name="frame">Where their values are looked up; those that are not fixed are null there.</param>
    /// <param name="slots">What each of them means.</param>
    sealed class Names(Names? parent, Frame frame, Meaning[] slots)
    {
        public readonly Names? Parent = parent;
        public readonly Frame Frame = frame;
        public readonly Meaning[] Slots = slots;
    }

    /// <summary>How many expressions are looked into, and how many calls within one another: functions may call themselves.</summary>
    const int MostExpressions = 2000, MostCalls = 16;

    Names names;
    int seen, calls;

    Reading(Names names) => this.names = names;

    /// <summary>The fields of the argument that are asked for by name.</summary>
    public HashSet<string> Fields { get; } = new(StringComparer.Ordinal);

    /// <summary>Whether something is done with the argument other than asking for its fields.</summary>
    public bool IsWhole { get; private set; }

    /// <summary>What a function does with an argument it hands on as it is.</summary>
    public static Reading Whole { get; } = new(new Names(null, new Frame(null, []), [])) { IsWhole = true };

    /// <summary>What a function looks at of its first argument; null where its text does not tell.</summary>
    /// <param name="body">The expression it works out.</param>
    /// <param name="parameters">How many parameters it has.</param>
    /// <param name="frame">The names it saw where it was written.</param>
    public static Reading? Of(Code body, int parameters, Frame? frame)
    {
        if (parameters == 0)
            return null;
        var slots = new Meaning[parameters];
        Array.Fill(slots, Meaning.Fixed);
        slots[0] = Meaning.Argument;
        var values = new MReference[parameters];
        Array.Fill(values, MNull.Value);
        var reading = new Reading(new Names(null, new Frame(frame, values), slots));
        var meaning = reading.Read(body);
        reading.IsWhole |= meaning == Meaning.Argument;
        return meaning == Meaning.Unknown ? null : reading;
    }

    public Meaning Read(Code code) => ++seen > MostExpressions ? Meaning.Unknown : code.Read(this);

    /// <summary>What comes of several expressions: fixed where all of them are.</summary>
    public Meaning Read(params ReadOnlySpan<Code> codes)
    {
        var together = Meaning.Fixed;
        foreach (var code in codes)
        {
            switch (Read(code))
            {
                case Meaning.Unknown:
                    return Meaning.Unknown;
                case Meaning.Argument:
                    IsWhole = true;
                    together = Meaning.Made;
                    break;
                case Meaning.Made:
                    together = Meaning.Made;
                    break;
            }
        }
        return together;
    }

    /// <summary>Whether steps that see each other, or the fields of a record, are the same whatever the function is given.</summary>
    public bool IsFixed(Code[] steps, Code? result)
    {
        var values = new MReference[steps.Length];
        var frame = new Frame(names.Frame, values);
        for (var i = 0; i < steps.Length; i++)
            values[i] = steps[i].Refer(frame);
        var before = names;
        names = new Names(before, frame, new Meaning[steps.Length]);
        // They are if they are as long as the others are taken to be.
        Array.Fill(names.Slots, Meaning.Fixed);
        var fixes = Array.TrueForAll(steps, s => Read(s) == Meaning.Fixed) && (result == null || Read(result) == Meaning.Fixed);
        names = before;
        return fixes;
    }

    /// <summary>A name so many frames out.</summary>
    public Meaning Name(int depth, int slot)
    {
        var at = names;
        for (; depth > 0 && at != null; depth--)
            at = at.Parent;
        return at == null ? Meaning.Fixed : at.Slots[slot];
    }

    /// <summary>A field of what an expression gives.</summary>
    public Meaning Field(Code target, string name)
    {
        var meaning = Read(target);
        if (meaning != Meaning.Argument)
            return meaning;
        Fields.Add(name);
        return Meaning.Made;
    }

    /// <summary>A call: of a function that is known, whose text is looked into where it has one.</summary>
    public Meaning Call(Code function, Code[] arguments)
    {
        var given = new Meaning[arguments.Length];
        for (var i = 0; i < given.Length; i++)
        {
            // Of all functions of lists these are understood with a list made of fields (measured with fifteen of them).
            given[i] = arguments[i] is ListCode list && i == 0 && Read(function) == Meaning.Fixed && Value(function) is LibraryFunction { Name: "List.Sum" or "List.Product" or "Text.Combine" }
                ? Read(list.Items) : Read(arguments[i]);
            if (given[i] == Meaning.Unknown)
                return Meaning.Unknown;
        }
        if (function is FunctionCode written)
            return Into(written.Body, written.Signature.Names.Count, names, names.Frame, arguments, given);
        if (Read(function) != Meaning.Fixed || Value(function) is not MFunction called)
            return Meaning.Unknown;
        if (called is Closure own)
            return Into(own.Body, own.Signature.Names.Count, null, own.Frame, arguments, given);
        if (given is [Meaning.Argument, Meaning.Fixed, ..] && called is LibraryFunction { Name: "Record.Field" or "Record.FieldOrDefault" } && !given.AsSpan(1).Contains(Meaning.Made)
            && Value(arguments[1]) is MText name)
        {
            Fields.Add(name.Text);
            return Meaning.Made;
        }
        if (given.Contains(Meaning.Argument))
            IsWhole = true;
        return Array.TrueForAll(given, m => m == Meaning.Fixed) ? Meaning.Fixed : Meaning.Made;
    }

    /// <summary>The text of a function that is called with arguments whose meaning is known.</summary>
    Meaning Into(Code body, int parameters, Names? around, Frame? frame, Code[] arguments, Meaning[] given)
    {
        if (given.Length > parameters || calls >= MostCalls)
            return Meaning.Unknown;
        var slots = new Meaning[parameters];
        var values = new MReference[parameters];
        for (var i = 0; i < parameters; i++)
        {
            slots[i] = i < given.Length ? given[i] : Meaning.Fixed;
            values[i] = i < given.Length && given[i] == Meaning.Fixed ? arguments[i].Refer(names.Frame) : MNull.Value;
        }
        var before = names;
        names = new Names(around, new Frame(frame, values), slots);
        calls++;
        var meaning = Read(body);
        calls--;
        names = before;
        return meaning;
    }

    /// <summary>The value of an expression that is fixed; null where it is an error.</summary>
    MValue? Value(Code code)
    {
        try
        {
            return code.Evaluate(names.Frame);
        }
        catch (MException error) when (!error.EndsRun)
        {
            return null;
        }
    }
}
