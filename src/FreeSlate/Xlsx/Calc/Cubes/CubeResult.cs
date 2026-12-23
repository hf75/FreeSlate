namespace FreeSlate.Xlsx.Calc.Cubes;

/// <summary>What a cube function gives beside the text or the number its cell shows; the letters are those of the file.</summary>
enum CubeKind : byte
{
    /// <summary>CUBEVALUE: the coordinates of the value.</summary>
    Value = (byte)'v',

    /// <summary>CUBEMEMBER: a member or a tuple.</summary>
    Member = (byte)'m',

    /// <summary>CUBERANKEDMEMBER: a member or a tuple out of a set.</summary>
    Ranked = (byte)'r',

    /// <summary>CUBESET: a set.</summary>
    Set = (byte)'s',

    /// <summary>CUBESETCOUNT: the set that was counted.</summary>
    Count = (byte)'c',

    /// <summary>CUBEMEMBERPROPERTY: a member and the name of the property.</summary>
    Property = (byte)'p',

    /// <summary>CUBEKPIMEMBER: a part of a key figure.</summary>
    Figure = (byte)'k',
}

/// <summary>
/// What stands behind a value a cube function gave: the member of the cube a text is the caption of, the set another one names, the place in the
/// cube a number comes from. It goes with the value through cells and functions that hand values on (=A5, IF, INDEX, FILTER), and is lost where
/// something new is made of it (A5&amp;"", A5+0); so another cube function finds the member and not only its caption, and a cell in General shows
/// a number in the format of its measure (measured with Excel 16, tests/corpus/xlsx/questions/cube/04-cells.txt).
/// </summary>
sealed class CubeResult(CubeKind kind, string connection) : IEquatable<CubeResult>
{
    public readonly CubeKind Kind = kind;

    public readonly string Connection = connection;

    /// <summary>The unique names of the members: of a tuple one for each, of a value its coordinates in the order of the arguments.</summary>
    public string[] Names { get; init; } = [];

    /// <summary>Which of the coordinates of a value are sets, not members; null for none.</summary>
    public bool[]? Sets { get; init; }

    /// <summary>The text of a set.</summary>
    public string Set { get; init; } = "";

    /// <summary>How a set is sorted, as CUBESET takes it: 0 not at all, 1 and 2 by a value, 3 and 4 by the captions, 5 and 6 in the order of the cube.</summary>
    public int Order { get; init; }

    /// <summary>The member or the tuple whose values sort a set.</summary>
    public string[] By { get; init; } = [];

    /// <summary>The format the cube gives a value.</summary>
    public CubeFormat Format { get; init; } = CubeFormat.None;

    /// <summary>The text the cell shows; "" beside a number.</summary>
    public string Text { get; init; } = "";

    /// <summary>Whether both stand for the same thing, whatever their cells show.</summary>
    public bool IsSame(CubeResult other) => ReferenceEquals(this, other) || Kind == other.Kind && Order == other.Order && Set == other.Set && Format == other.Format
        && string.Equals(Connection, other.Connection, StringComparison.OrdinalIgnoreCase) && Names.AsSpan().SequenceEqual(other.Names) && By.AsSpan().SequenceEqual(other.By)
        && (Sets ?? []).AsSpan().SequenceEqual(other.Sets ?? []);

    public bool Equals(CubeResult? other) => other != null && Text == other.Text && IsSame(other);

    public override bool Equals(object? other) => Equals(other as CubeResult);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.Add(Kind);
        hash.Add(Set);
        foreach (var name in Names)
            hash.Add(name);
        return hash.ToHashCode();
    }

    /// <summary>The same with another text to show.</summary>
    public CubeResult Showing(string text) => new(Kind, Connection) { Names = Names, Sets = Sets, Set = Set, Order = Order, By = By, Format = Format, Text = text };

    public override string ToString() => Text;
}
