namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>What a part of an expression comes to: a value, a member, a tuple, a set, something of the model, or an error.</summary>
readonly struct Result
{
    /// <summary>What a function gives where there is no member: the parent of (All).</summary>
    sealed class NoMember;

    static readonly NoMember nothing = new();

    /// <summary>What it is, if it is no value.</summary>
    readonly object? item;

    /// <summary>The value; a blank for all that is none.</summary>
    public readonly ModelValue Value;

    Result(object item) => this.item = item;

    Result(in ModelValue value) => Value = value;

    /// <summary>NULL, an empty value.</summary>
    public static readonly Result Blank;

    /// <summary>No member.</summary>
    public static readonly Result None = new(nothing);

    public static Result Of(in ModelValue value) => new(value);
    public static Result Of(Member? member) => member == null ? None : new(member);
    public static Result Of(Member[] tuple) => new((object)tuple);
    public static Result Of(TupleSet set) => new(set);
    public static Result Of(Hierarchy hierarchy) => new(hierarchy);
    public static Result Of(Level level) => new(level);
    public static Result Of(Dimension dimension) => new(dimension);
    public static Result Of(Level[] levels) => new((object)levels);
    public static Result Of(MdxException error) => new(error);
    public static Result Fail(string message) => new(new MdxException(message));

    public bool IsValue => item == null;
    public bool IsBlank => item == null && Value.IsBlank;
    public bool IsNone => item is NoMember;

    public Member? Member => item as Member;
    public Member[]? Tuple => item as Member[];
    public TupleSet? Set => item as TupleSet;
    public Hierarchy? Hierarchy => item as Hierarchy;
    public Level? Level => item as Level;
    public Dimension? Dimension => item as Dimension;

    /// <summary>All levels of a hierarchy: they can be counted.</summary>
    public Level[]? Levels => item as Level[];
    public bool IsLevels => item is Level[];
    public MdxException? Error => item as MdxException;

    public override string ToString() => item?.ToString() ?? Value.ToString();
}

/// <summary>A set a function goes through, and where it is in it: what .Current of the set's name means.</summary>
sealed class Loop(string? name, TupleSet set, int index, Loop? outer)
{
    public readonly string? Name = name;
    public readonly TupleSet Set = set;
    public readonly int Index = index;
    public readonly Loop? Outer = outer;
}

/// <summary>Whose formula is being calculated and for which cell, and who asked for that.</summary>
sealed class Caller(Member definition, Context cell, Caller? outer)
{
    public readonly Member Definition = definition;
    public readonly Context Cell = cell;
    public readonly Caller? Outer = outer;
    public readonly int Depth = outer == null ? 1 : outer.Depth + 1;
}

/// <summary>Where an expression is calculated: in which cell, within which loops, and in whose formula it stands.</summary>
readonly struct Place(Context cell, Loop? loop, Caller? caller)
{
    public readonly Context Cell = cell;
    public readonly Loop? Loop = loop;
    public readonly Caller? Caller = caller;

    public Place At(Context other) => new(other, Loop, Caller);
}
