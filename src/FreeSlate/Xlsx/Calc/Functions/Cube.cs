using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Calc;

// The functions that ask cubes: CUBEVALUE and its like over the workbook's data model, or over cubes a program answers for. What Excel takes for a
// member or a set, and which error it shows for what is none, was measured cell by cell (tests/corpus/xlsx/questions/cube/04-cells.txt).
static partial class Functions
{
    /// <summary>How many arguments the functions take and how each is treated, measured by what Excel makes of formulas of the older kind: =CUBEVALUE(@A1:A3,B1:B3).</summary>
    static readonly (string Name, int Least, int Most, string Classes)[] cubeFunctions =
    [
        ("CUBEVALUE", 1, 255, "v+R"),
        ("CUBEMEMBER", 2, 3, "vRv"),
        ("CUBESET", 2, 5, "vRvvv"),
        ("CUBERANKEDMEMBER", 3, 4, "vvvv"),
        ("CUBESETCOUNT", 1, 1, "v"),
        ("CUBEMEMBERPROPERTY", 3, 3, "vvv"),
        ("CUBEKPIMEMBER", 3, 4, "vvvv"),
    ];

    static void RegisterCube()
    {
        Set("CUBEVALUE", CubeValue, FunctionFlags.Cube);
        Set("CUBEMEMBER", CubeMember, FunctionFlags.Cube);
        Set("CUBESET", CubeSet, FunctionFlags.Cube);
        Set("CUBERANKEDMEMBER", CubeRankedMember, FunctionFlags.Cube);
        Set("CUBESETCOUNT", CubeSetCount, FunctionFlags.Cube);
        Set("CUBEMEMBERPROPERTY", CubeMemberProperty, FunctionFlags.Cube);
        Set("CUBEKPIMEMBER", CubeKpiMember, FunctionFlags.Cube);
    }

    // ------------------------------------------------------------------------------------------------- the functions

    static Value CubeValue(ref Args a)
    {
        if (Failing(ref a, 1) is { } failure)
            return failure;
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        var (names, hierarchies, asked) = (new List<string>(), new List<string>(), new List<(string Name, bool IsSet)>());
        List<CubeSet>? sets = null;
        for (var i = 1; i < a.Count; i++)
        {
            if (One(ref a, i) is { Cube.Kind: CubeKind.Set } cell)
            {
                var set = cube.Set(cell.Cube.Set);
                // An empty set stands for nothing that could be looked at (measured, with hierarchies and without).
                if (!set.IsKnown || set.First.Length == 0)
                    return Fault(ref a, set);
                // Of a set over several hierarchies only the first one counts here; where another is said twice, the cube decides (measured).
                if (hierarchies.Contains(set.Hierarchies[0]))
                    return Value.BadValue;
                hierarchies.Add(set.Hierarchies[0]);
                (sets ??= []).Add(set);
                asked.Add((set.Text, true));
                continue;
            }
            if (Members(ref a, i, cube, out none) is not { } tuple)
                return none;
            // The same hierarchy in two arguments is another fault than in one (measured).
            if (tuple.Hierarchies.Any(hierarchies.Contains))
                return Value.BadValue;
            names.AddRange(tuple.Names);
            hierarchies.AddRange(tuple.Hierarchies);
            asked.AddRange(tuple.Names.Select(n => (n, false)));
        }
        string[] ofMembers = [.. hierarchies.Where(h => sets == null || !sets.Exists(s => s.Hierarchies[0] == h))];
        var value = cube.Cell([.. names], ofMembers, sets == null ? [] : [.. sets]);
        if (value.Waits)
        {
            if (a.E.Calc.Gathers)
            {
                a.E.Calc.Awaits = true;
                return Value.Zero;
            }
            cube.Ask();
        }
        if (!value.IsKnown)
            return Fault(ref a, value);
        var result = new CubeResult(CubeKind.Value, cube.Connection)
        {
            Names = [.. asked.Select(x => x.Name)],
            Sets = sets == null ? null : [.. asked.Select(x => x.IsSet)],
            Format = CubeFormat.Of(value.Format),
        };
        // A text is itself, a number or a date its number; a logical value and nothing are the empty text (measured).
        return value.Value.Kind switch
        {
            ModelValue.TextKind => Value.Of(result.Showing(value.Value.Text)),
            0 or ModelValue.LogicalKind or ModelValue.BinaryKind => Value.Of(result),
            _ when !double.IsFinite(value.Value.Number) => Value.NA,
            _ => Value.Of(value.Value.Number, result),
        };
    }

    static Value CubeMember(ref Args a)
    {
        if (Failing(ref a, 1) is { } failure)
            return failure;
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        // Rows and columns of members at once are no tuple; the cell shows nothing (measured).
        if (a[1].Kind is Kind.Reference or Kind.Array && IsBlock(a[1]))
            return Value.Of("");
        if (Members(ref a, 1, cube, out none) is not { } tuple)
            return none;
        return Value.Of(new CubeResult(CubeKind.Member, cube.Connection) { Names = tuple.Names, Text = Caption(ref a, 2, tuple.Caption) });
    }

    static Value CubeSet(ref Args a)
    {
        if (Failing(ref a, 1) is { } failure)
            return failure;
        // That the order is no number is seen before the connection is looked for (measured).
        var caption = Caption(ref a, 2, "");
        var order = a.Number(3, 0);
        if (a.Failed)
            return a.Failure;
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        if (SetText(ref a, 1, cube, out none) is not { } text)
            return none;
        string[] by = [];
        if (!a.Absent(4))
        {
            // What it is sorted by has to be a member even where it is not sorted; a value of a cube is as little one as a text (measured).
            if (One(ref a, 4).Cube is { Kind: CubeKind.Value or CubeKind.Count })
                return Value.NA;
            if (Members(ref a, 4, cube, out none) is not { } tuple)
                return none;
            by = tuple.Names;
        }
        var how = Math.Truncate(order);
        if (how is < 0 or > 6)
            return Value.NA;
        if (how is 1 or 2 && by.Length == 0)
            return Value.BadValue;
        var set = cube.Set(text, (int)how, how is 1 or 2 ? by : null);
        if (!set.IsKnown)
            return Fault(ref a, set);
        return Value.Of(new CubeResult(CubeKind.Set, cube.Connection) { Set = text, Order = (int)how, By = set.By, Text = caption });
    }

    static Value CubeRankedMember(ref Args a)
    {
        // That the rank is no number is seen before the connection is looked for (measured).
        var rank = Math.Truncate(a.Number(2));
        var caption = a.Absent(3) ? null : a.Text(3);
        if (a.Failed)
            return a.Failure;
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        CubeSet set;
        switch (a[1])
        {
            case { Cube: { Kind: CubeKind.Set } of }:
                set = cube.Set(of.Set, of.Order, of.By);
                break;
            case { Cube: { Kind: not CubeKind.Value and not CubeKind.Count } }:
                return Value.BadValue;
            case { Kind: Kind.Text, Cube: null, Text.Length: > 0 } text:
                set = cube.Set(text.Text);
                break;
            default:
                return Value.NA;
        }
        if (!set.IsKnown)
            return Fault(ref a, set);
        if (rank is < 1 or > int.MaxValue || cube.Ranked(set, (int)rank) is not { } tuple)
            return Value.NA;
        if (!tuple.IsKnown)
            return Fault(ref a, tuple);
        return Value.Of(new CubeResult(CubeKind.Ranked, cube.Connection) { Names = tuple.Names, Text = caption ?? tuple.Caption });
    }

    static Value CubeSetCount(ref Args a)
    {
        // The set brings its connection; a text has none (measured).
        if (a[0].Cube is not { } of || of.Kind is CubeKind.Value or CubeKind.Count)
            return a[0].Kind == Kind.Error ? a[0] : Value.NA;
        if (of.Kind != CubeKind.Set)
            return Value.BadValue;
        if (Source(ref a, of.Connection, out var none) is not { } cube)
            return none;
        var count = cube.Count(of.Set);
        if (!count.IsKnown)
            return Fault(ref a, count);
        return Value.Of(count.Number, new CubeResult(CubeKind.Count, cube.Connection) { Set = of.Set, Order = of.Order, By = of.By });
    }

    static Value CubeMemberProperty(ref Args a)
    {
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        var name = a.Text(2);
        if (a.Failed)
            return a.Failure;
        if (a[1].Cube is { Kind: CubeKind.Set })
            return Value.BadValue;
        if (Members(ref a, 1, cube, out none) is not { } tuple)
            return none;
        // Members of the workbook's own model have no properties for cells, whatever they are called (measured).
        if (cube.IsModel)
            return Value.NA;
        var value = cube.Property(tuple.Names[^1], name);
        if (!value.IsKnown)
            return Fault(ref a, value);
        var result = new CubeResult(CubeKind.Property, cube.Connection) { Names = [tuple.Names[^1]], Set = name };
        return value.Value.Kind is 0 or ModelValue.TextKind ? Value.Of(result.Showing(value.Value.Text)) : Value.Of(value.Value.Number, result);
    }

    static Value CubeKpiMember(ref Args a)
    {
        var (name, property) = (a.Text(1), Math.Truncate(a.Number(2)));
        var caption = a.Absent(3) ? null : a.Text(3);
        if (a.Failed)
            return a.Failure;
        if (Source(ref a, 0, out var none) is not { } cube)
            return none;
        if (name.Length == 0 || property is < 1 or > 6)
            return Value.NA;
        var member = cube.Figure(name, (int)property);
        if (!member.IsKnown)
            return Fault(ref a, member);
        // What the cell shows for the parts is this engine's own: Excel opens no workbook with a key figure that it did not make itself, and its
        // object model makes none, so there was nothing to measure.
        string[] parts = ["", " Goal", " Status", " Trend", " Weight", " Current Time Member"];
        return Value.Of(new CubeResult(CubeKind.Figure, cube.Connection) { Names = member.Names, Set = name, Order = (int)property, Text = caption ?? name + parts[(int)property - 1] });
    }

    // ------------------------------------------------------------------------------------------------- what the arguments mean

    /// <summary>The first error among the arguments that may be ranges, from one on: the function gives it. Others are looked at before the function is called.</summary>
    static Value? Failing(ref Args a, int from)
    {
        for (var i = from; i < a.Count; i++)
        {
            if (One(ref a, i) is { Kind: Kind.Error } error)
                return error;
        }
        return null;
    }

    /// <summary>An argument that is one value, the one cell of a range among them; for several the argument as it is.</summary>
    static Value One(ref Args a, int index) => a[index] is { Kind: Kind.Reference, Reference.IsSingleCell: true } or { Kind: Kind.Array, Array.Count: 1 } ? a.E.One(a[index]) : a[index];

    /// <summary>The cube a connection leads to; null with what the function gives where there is none or it cannot be asked.</summary>
    static CubeSource? Source(ref Args a, int index, out Value none)
    {
        none = Value.NA;
        // Blanks around the name count, and so does what is no text (measured).
        return a[index].Kind == Kind.Text ? Source(ref a, a[index].Text, out none) : null;
    }

    static CubeSource? Source(ref Args a, string connection, out Value none)
    {
        none = Value.NA;
        var cube = a.E.Calc.Cubes.Source(connection);
        if (cube?.Unable is not { } unable)
            return cube;
        none = a.E.NotAvailable(unable);
        return null;
    }

    /// <summary>What a function gives where the cube has no answer.</summary>
    static Value Fault(ref Args a, CubeAnswer answer) => answer.Unable is { } unable ? a.E.NotAvailable(unable) : Value.Fail(answer.Error ?? CellError.NotAvailable);

    /// <summary>
    /// The member or the tuple an argument means: that of a cell with one, that a text names, and of several cells or an array the tuple of all of
    /// them. Null with the error for what is none: #N/A, but #VALUE! for a cell with a set or a value of a cube (measured).
    /// </summary>
    static CubeTuple? Members(ref Args a, int index, CubeSource cube, out Value none)
    {
        var value = One(ref a, index);
        none = Value.NA;
        if (value.Kind is not (Kind.Reference or Kind.Array))
            return Member(ref a, value, cube, out none);
        if (IsBlock(value))
            return null;
        var (names, hierarchies, caption) = (new List<string>(), new List<string>(), "");
        foreach (var item in Items(a.E.Calc, value))
        {
            if (Member(ref a, item, cube, out none) is not { } one)
            {
                // A set among several cells is another fault than one by itself (measured).
                if (item.Cube != null)
                    none = Value.NA;
                return null;
            }
            if (one.Hierarchies.Any(hierarchies.Contains))
            {
                none = Value.NA;
                return null;
            }
            names.AddRange(one.Names);
            hierarchies.AddRange(one.Hierarchies);
            caption = one.Caption;
        }
        // Each by itself may be there and no row have all of them.
        var tuple = cube.Together([.. names]);
        if (tuple.IsKnown)
            return tuple;
        none = Fault(ref a, tuple);
        return null;
    }

    /// <summary>Whether a range or an array has several rows and several columns.</summary>
    static bool IsBlock(in Value of)
    {
        if (of.IsArray)
            return of.Array.Rows > 1 && of.Array.Columns > 1;
        for (var area = of.Reference; area != null; area = area.Next)
        {
            if (area.Range is { Rows: > 1, Columns: > 1 })
                return true;
        }
        return false;
    }

    /// <summary>The values of a range or an array, row by row, one area behind the other (measured: =CUBEVALUE("ThisWorkbookDataModel",(A1,C1)) takes both).</summary>
    static IEnumerable<Value> Items(Calculator calculator, Value of)
    {
        if (of.IsArray)
        {
            for (var i = 0; i < of.Array.Count; i++)
                yield return of.Array[i / of.Array.Columns, i % of.Array.Columns];
            yield break;
        }
        for (var area = of.Reference; area != null; area = area.Next)
        {
            for (var row = area.Range.Row; row < area.Range.Row + area.Range.Rows; row++)
            {
                for (var column = area.Range.Column; column < area.Range.Column + area.Range.Columns; column++)
                    yield return calculator.Read(area.Sheet, row, column);
            }
        }
    }

    static CubeTuple? Member(ref Args a, in Value value, CubeSource cube, out Value none)
    {
        CubeTuple tuple;
        none = Value.NA;
        switch (value)
        {
            case { Kind: Kind.Error }:
                none = value;
                return null;
            case { Cube.Kind: CubeKind.Member or CubeKind.Ranked or CubeKind.Figure or CubeKind.Property }:
                tuple = cube.Tuple(value.Cube.Names);
                break;
            case { Cube: not null }:
                none = Value.BadValue;
                return null;
            case { Kind: Kind.Text, Text.Length: > 0 }:
                tuple = cube.Member(value.Text);
                break;
            default:
                return null;
        }
        if (tuple.IsKnown)
            return tuple;
        none = Fault(ref a, tuple);
        return null;
    }

    /// <summary>
    /// The text of the set an argument means: a text itself, the set of a cell without its order, the members of several cells or an array in braces,
    /// each as a tuple: {([Products].[Color].&amp;[Red]),([Products].[Color].&amp;[Blue])}.
    /// </summary>
    static string? SetText(ref Args a, int index, CubeSource cube, out Value none)
    {
        var value = One(ref a, index);
        none = Value.NA;
        if (value.Kind is not (Kind.Reference or Kind.Array))
        {
            if (value is { Kind: Kind.Text, Cube: null, Text.Length: > 0 })
                return value.Text;
            return Part(ref a, value, cube, out none) is not { } one ? null : value.Cube is { Kind: CubeKind.Set } ? one : $"{{{one}}}";
        }
        var parts = new List<string>();
        foreach (var item in Items(a.E.Calc, value))
        {
            // Texts are taken as they stand: they may mean sets (measured).
            var part = item is { Kind: Kind.Text, Cube: null, Text.Length: > 0 } ? item.Text : Part(ref a, item, cube, out none);
            if (part == null)
                return null;
            parts.Add(part);
        }
        return $"{{{string.Join(',', parts)}}}";

        static string? Part(ref Args a, in Value value, CubeSource cube, out Value none)
        {
            none = Value.NA;
            if (value.Cube is { Kind: CubeKind.Set } set)
                return set.Set;
            // A value of a cube is no member here, and another error than for CUBEVALUE (measured).
            if (value.Cube is { Kind: CubeKind.Value or CubeKind.Count })
                return null;
            return Member(ref a, value, cube, out none) is { } tuple ? $"({string.Join(',', tuple.Names)})" : null;
        }
    }

    /// <summary>What a cell is to show for a member or a set: the text given for it, in the language of the workbook, else its own.</summary>
    static string Caption(ref Args a, int index, string own) => a.Absent(index) ? own : a.Text(index);
}
