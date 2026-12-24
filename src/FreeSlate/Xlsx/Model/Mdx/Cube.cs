using System.Globalization;
using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>
/// A data model as a cube, as cube functions, pivot tables and queries in MDX see it: every table is a dimension; every column is a hierarchy of it
/// with the level (All) and one with its values, and so are the hierarchies that were made of columns; the measures are a dimension of their own.
/// Everything here was measured with queries to Excel's engine (tests/corpus/xlsx/questions/cube).
/// </summary>
sealed class Cube
{
    /// <summary>What the engine calls the cube.</summary>
    public const string Name = "Model";

    public readonly ModelStore Store;
    public readonly Culture Culture;
    public readonly Dimension[] Dimensions;

    /// <summary>The hierarchies of all tables: of each first those of columns in their order, then those made by somebody.</summary>
    public readonly Hierarchy[] Hierarchies;

    public readonly Hierarchy Measures;

    /// <summary>The columns of the model that hierarchies use, each with its place in a list of coordinates.</summary>
    public readonly ColumnStore[] Columns;

    readonly int version;

    Cube(DataModel model, Culture culture, int version)
    {
        this.version = version;
        (Store, Culture) = (ModelStore.Of(model), culture);
        var columns = new List<ColumnStore>();
        var hierarchies = new List<Hierarchy>();
        Dimensions = new Dimension[Store.Tables.Length];
        for (var i = 0; i < Dimensions.Length; i++)
        {
            var table = Store.Tables[i];
            var dimension = Dimensions[i] = new Dimension(this, table.Name, table);
            var first = columns.Count;
            foreach (var column in table.Columns)
            {
                hierarchies.Add(new Hierarchy(dimension, hierarchies.Count, column.Name, [(column.Name, column, columns.Count)], false));
                columns.Add(column);
            }
            foreach (var made in table.Table!.Hierarchies)
            {
                // A level whose column is gone takes the levels below it along with it.
                var levels = made.Levels.Select(l => (l.Name, Column: Array.Find(table.Columns, c => ReferenceEquals(c.Model, l.Column)))).TakeWhile(l => l.Column != null).ToArray();
                if (levels.Length > 0)
                    hierarchies.Add(new Hierarchy(dimension, hierarchies.Count, made.Name, [.. levels.Select(l => (l.Name, l.Column!, first + l.Column!.Index))], true));
            }
            dimension.Hierarchies = [.. hierarchies.Where(h => h.Dimension == dimension)];
        }
        (Columns, Hierarchies) = ([.. columns], [.. hierarchies]);
        var measures = new Dimension(this, "Measures", null);
        Measures = new Hierarchy(measures, -1, "Measures", [], false);
        measures.Hierarchies = [Measures];
    }

    /// <summary>The cube of a model as it is now, with names and numbers in a language; kept until the model changes.</summary>
    public static Cube Of(DataModel model, Culture culture)
    {
        lock (model.StoreLock)
        {
            if (model.Cube is not { } cube || cube.version != model.Version || cube.Culture != culture)
                model.Cube = cube = new Cube(model, culture, model.Version);
            return cube;
        }
    }

    // ---- Measures

    readonly Dictionary<string, Member?> measures = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The member a query without a measure asks for: it is 1 wherever there is something.</summary>
    public Member NoMeasure => Measure(Storage.Definitions.NoMeasure)!;

    /// <summary>A measure of the model by its name, also a hidden one, one of a key figure, or one that counts the rows of a table; null where there is none.</summary>
    public Member? Measure(string name)
    {
        lock (measures)
        {
            if (!measures.TryGetValue(name, out var member))
                measures[name] = member = Make(name);
            return member;
        }
    }

    Member? Make(string name)
    {
        // What a pivot table asks to count the records behind a value (measured: "__XL_Count Sales" is their number).
        const string count = "__XL_Count ";
        if (name.Equals(Storage.Definitions.NoMeasure, StringComparison.OrdinalIgnoreCase))
            return new Member(Measures, Storage.Definitions.NoMeasure, new MeasureOf(null, null, "1", "", ModelType.WholeNumber));
        if (Store.Model.Measure(name) is { } measure)
            return new Member(Measures, measure.Name, new MeasureOf(measure, measure.Table, DaxLexer.Bracket(measure.Name), measure.Format, null));
        if (name.StartsWith(count, StringComparison.OrdinalIgnoreCase) && Store[name[count.Length..]] is { } table)
            return new Member(Measures, count + table.Name, new MeasureOf(null, table.Table, $"COUNTROWS({DaxLexer.Table(table.Name)})", "", ModelType.WholeNumber));
        // The goal, the state and the trend of a key figure are measures too, named after it.
        foreach (var (kind, part) in KpiParts)
        {
            if (!name.StartsWith('_') || !name.EndsWith(part, StringComparison.OrdinalIgnoreCase) || name.Length <= part.Length + 1)
                continue;
            if (Store.Model.Measure(name[1..^part.Length]) is { Kpi: { } kpi } figure && Formula(kpi, kind) is { Length: > 0 } formula)
                return new Member(Measures, $"_{figure.Name}{part}", new MeasureOf(null, figure.Table, formula, kind == KpiPart.Goal ? kpi.TargetFormat : "", null));
        }
        return null;
    }

    static readonly (KpiPart Kind, string Name)[] KpiParts = [(KpiPart.Goal, " Goal"), (KpiPart.Status, " Status"), (KpiPart.Trend, " Trend")];

    static string Formula(ModelKpi kpi, KpiPart part) => part switch { KpiPart.Goal => kpi.Target, KpiPart.Status => kpi.Status, KpiPart.Trend => kpi.Trend, _ => "" };

    /// <summary>The measure with a part of a key figure; null where the model has no such figure, or the figure no such part.</summary>
    public Member? Kpi(string name, KpiPart part)
    {
        if (Store.Model.Measure(name) is not { Kpi: { } kpi } figure)
            return null;
        if (part == KpiPart.Value)
            return Measure(figure.Name);
        return Formula(kpi, part).Trim().Length == 0 ? null : Measure($"_{figure.Name}{Array.Find(KpiParts, p => p.Kind == part).Name}");
    }

    /// <summary>The measures lists show: those of the tables in their order without the hidden ones; also those Excel made for pivot tables (measured).</summary>
    public Member[] VisibleMeasures => visible ??= [.. Store.Model.Tables.SelectMany(t => t.Measures).Where(m => !m.Hidden).Select(m => Measure(m.Name)!)];

    Member[]? visible;

    // ---- Names

    /// <summary>[Sales], with a closing bracket in the name written twice.</summary>
    public static string Bracket(string name) => "[" + name.Replace("]", "]]", StringComparison.Ordinal) + "]";

    public static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    public Dimension? Dimension(string name) => Same(name, "Measures") ? Measures.Dimension : Array.Find(Dimensions, d => Same(d.Name, name));
}

/// <summary>What a key figure consists of.</summary>
enum KpiPart
{
    Value,
    Goal,
    Status,
    Trend,
}

/// <summary>A table of the model as a cube shows it.</summary>
/// <param name="Table">Its rows; null for the dimension of the measures.</param>
sealed class Dimension(Cube cube, string name, TableStore? table)
{
    public readonly Cube Cube = cube;
    public readonly string Name = name;
    public readonly string UniqueName = Cube.Bracket(name);
    public readonly TableStore? Table = table;

    public Hierarchy[] Hierarchies = [];

    /// <summary>Whether its rows are days (the table is marked so): then functions of time know it by themselves.</summary>
    public bool IsTime => Table?.Table?.DateColumn != null;

    /// <summary>The hierarchy that is meant where only the table is named: the first that somebody made, else the first column.</summary>
    public Hierarchy? Default => Array.Find(Hierarchies, h => h.IsMade) ?? Hierarchies.FirstOrDefault();

    public override string ToString() => UniqueName;
}

/// <summary>A level of a hierarchy: (All), or the values of a column within those of the levels above.</summary>
/// <param name="Column">The column its members are values of; null for (All).</param>
/// <param name="Place">The place of the column in <see cref="Cube.Columns"/>.</param>
sealed class Level(Hierarchy hierarchy, int depth, string name, ColumnStore? column, int place)
{
    public readonly Hierarchy Hierarchy = hierarchy;

    /// <summary>0 for the first.</summary>
    public readonly int Depth = depth;

    public readonly string Name = name;
    public readonly ColumnStore? Column = column;
    public readonly int Place = place;

    public string UniqueName => Hierarchy.UniqueName + "." + Cube.Bracket(Name);

    public Member[] Members => Hierarchy.At(Depth);

    public override string ToString() => UniqueName;
}

/// <summary>A hierarchy: that of a column, one made of several columns, or that of the measures.</summary>
sealed class Hierarchy
{
    public readonly Dimension Dimension;

    /// <summary>Its place in <see cref="Cube.Hierarchies"/>; -1 for the measures.</summary>
    public readonly int Index;

    public readonly string Name;
    public readonly string UniqueName;

    /// <summary>Whether somebody made it, of one column or several; every column has one of its own without that.</summary>
    public readonly bool IsMade;

    /// <summary>The levels, (All) first; the measures have a single one.</summary>
    public readonly Level[] Levels;

    public readonly Member All;

    public Hierarchy(Dimension dimension, int index, string name, (string Name, ColumnStore Column, int Place)[] levels, bool made)
    {
        (Dimension, Index, Name, IsMade) = (dimension, index, name, made);
        var measures = index < 0;
        UniqueName = measures ? "[Measures]" : dimension.UniqueName + "." + Cube.Bracket(name);
        Levels = measures ? [new Level(this, 0, "MeasuresLevel", null, -1)] : [new Level(this, 0, "(All)", null, -1), .. levels.Select((l, i) => new Level(this, i + 1, l.Name, l.Column, l.Place))];
        All = new Member(this, "All");
    }

    public Cube Cube => Dimension.Cube;

    public bool IsMeasures => Index < 0;

    /// <summary>Whether each member of a level has one parent only, whatever the way to it: then its key alone names it.</summary>
    public bool IsNatural
    {
        get
        {
            if (natural == null)
            {
                Build();
                natural = true;
                for (var depth = 2; depth < Levels.Length && natural.Value; depth++)
                {
                    var seen = new HashSet<int>();
                    foreach (var member in At(depth))
                        natural = natural.Value && (member.IsUnknown || seen.Add(member.Code));
                }
            }
            return natural.Value;
        }
    }

    bool? natural;

    // ---- Members

    /// <summary>All members in their order: each before those below it.</summary>
    Member[]? all;

    /// <summary>For each level its members in their order.</summary>
    Member[][]? levels;

    /// <summary>Of the hierarchy of one column: the members by the codes of their values.</summary>
    Member?[]? byCode;

    /// <summary>For each level the first member with a value.</summary>
    Dictionary<int, Member>?[]? firsts;

    readonly Lock making = new();

    /// <summary>All members: (All) first, each followed by those below it.</summary>
    public Member[] Members
    {
        get
        {
            if (IsMeasures)
                return Cube.VisibleMeasures;
            Build();
            return all!;
        }
    }

    /// <summary>The members of a level in their order.</summary>
    public Member[] At(int depth)
    {
        if (IsMeasures)
            return Cube.VisibleMeasures;
        if (depth == 0)
            return [All];
        Build();
        return levels![depth];
    }

    /// <summary>
    /// The member of a column's hierarchy for the value with a code. Blanks and keys that other tables have and this one does not are one member, as a
    /// filter on the column sees them.
    /// </summary>
    public Member OfCode(int code)
    {
        lock (making)
        {
            byCode ??= new Member?[Levels[1].Column!.Values.Length];
            return byCode[code] ??= new Member(this, 1, All, code, false);
        }
    }

    /// <summary>The first member of a level with a value; null where there is none.</summary>
    public Member? First(int depth, int code)
    {
        var column = Levels[depth].Column!;
        if ((uint)code >= (uint)column.Values.Length)
            return null;
        if (Levels.Length == 2)
            return IsThere(code) ? OfCode(code) : null;
        Build();
        lock (making)
        {
            firsts ??= new Dictionary<int, Member>?[Levels.Length];
            if (firsts[depth] is not { } known)
            {
                firsts[depth] = known = [];
                foreach (var member in levels![depth])
                    known.TryAdd(member.Code, member);
            }
            return known.GetValueOrDefault(code);
        }
    }

    /// <summary>Whether a value of a column's hierarchy has a row, or is the blank for keys this table does not know.</summary>
    bool IsThere(int code)
    {
        var column = Levels[1].Column!;
        return column.CountOf(code) > 0 || code == 0 && column.Table.HasBlankRow;
    }

    void Build()
    {
        lock (making)
        {
            if (all != null)
                return;
            if (Levels.Length == 2)
                BuildColumn();
            else
                BuildTree();
        }
    }

    /// <summary>
    /// The members of a column: its values in the order they are shown in, by the column it is sorted by where there is one. Blanks of its own come
    /// first, as blanks do; where only keys without a row here are blank, their member is the last (measured).
    /// </summary>
    void BuildColumn()
    {
        var column = Levels[1].Column!;
        var order = Request.Order(column);
        var own = column.CountOf(0) > 0;
        var codes = Enumerable.Range(1, Math.Max(column.Values.Length - 1, 0)).Where(code => column.CountOf(code) > 0).ToArray();
        Array.Sort(Array.ConvertAll(codes, code => order[code]), codes);
        List<int> sorted = [.. codes];
        if (own)
        {
            // Among numbers a blank stands before zero in other orders; members have it before the negative ones as well.
            sorted.Insert(0, 0);
        }
        else if (column.Table.HasBlankRow)
            sorted.Add(0);
        var members = sorted.Select(OfCode).ToArray();
        for (var i = 0; i < members.Length; i++)
            (members[i].Start, members[i].End, members[i].Place) = (i + 1, i + 2, i);
        (All.Start, All.End) = (0, members.Length + 1);
        levels = [[All], members];
        all = [All, .. members];
    }

    /// <summary>
    /// The members of a hierarchy of several columns: the values that stand together in a row, sorted level by level. Keys without a row here have a
    /// branch of their own at the very end, also where the table has blanks itself (measured).
    /// </summary>
    void BuildTree()
    {
        var columns = Levels[1..].Select(l => l.Column!).ToArray();
        var orders = Array.ConvertAll(columns, Request.Order);
        var table = columns[0].Table;
        var codes = Array.ConvertAll(columns, c => c.Codes);
        var groups = Tuples.Groups(codes, table.Rows, out var groupOf);
        var rows = new int[groups];
        Array.Fill(rows, -1);
        for (var row = 0; row < groupOf.Length; row++)
        {
            if (rows[groupOf[row]] < 0)
                rows[groupOf[row]] = row;
        }
        Array.Sort(rows, (a, b) =>
        {
            for (var i = 0; i < codes.Length; i++)
            {
                var (x, y) = (codes[i][a], codes[i][b]);
                if (x != y)
                    return x == 0 ? -1 : y == 0 ? 1 : orders[i][x].CompareTo(orders[i][y]) is var by && by != 0 ? by : x.CompareTo(y);
            }
            return 0;
        });
        var made = new List<Member>(rows.Length + 1) { All };
        var perLevel = new List<Member>[Levels.Length];
        for (var i = 0; i < perLevel.Length; i++)
            perLevel[i] = i == 0 ? [All] : [];
        var open = new Member[Levels.Length];
        open[0] = All;
        All.Start = 0;
        var before = -1;
        foreach (var row in rows)
        {
            var depth = 1;
            while (before >= 0 && depth < Levels.Length && codes[depth - 1][row] == codes[depth - 1][before])
                depth++;
            before = row;
            for (; depth < Levels.Length; depth++)
                Add(depth, codes[depth - 1][row], false);
        }
        if (table.HasBlankRow)
        {
            for (var depth = 1; depth < Levels.Length; depth++)
                Add(depth, 0, true);
        }
        for (var depth = 0; depth < Levels.Length; depth++)
        {
            if (open[depth] is { } last)
                last.End = made.Count;
        }
        // What was closed earlier ends where the next of its level or of one above begins.
        for (var i = made.Count - 1; i >= 0; i--)
        {
            if (made[i].End > 0)
                continue;
            var end = i + 1;
            while (end < made.Count && made[end].Depth > made[i].Depth)
                end = made[end].End;
            made[i].End = end;
        }
        levels = [.. perLevel.Select(l => l.ToArray())];
        all = [.. made];

        void Add(int depth, int code, bool unknown)
        {
            var member = new Member(this, depth, open[depth - 1], code, unknown) { Start = made.Count, Place = perLevel[depth].Count };
            open[depth] = member;
            for (var below = depth + 1; below < open.Length; below++)
                open[below] = null!;
            made.Add(member);
            perLevel[depth].Add(member);
        }
    }

    public override string ToString() => UniqueName;
}

/// <summary>What a measure is calculated by.</summary>
/// <param name="Model">The measure of the model; null for those a cube has beside them.</param>
/// <param name="Formula">What stands for it in DAX.</param>
/// <param name="Type">The type of its values where that is known without calculating.</param>
sealed record MeasureOf(ModelMeasure? Model, ModelTable? Table, string Formula, string Format, ModelType? Type);

/// <summary>A member a query defines: what it is called and how it is calculated.</summary>
/// <param name="Order">Of several that meet in one cell the one with the highest is calculated last, from what the others give.</param>
sealed record Calculated(Node Formula, double? Order, Dictionary<string, Node> Properties, int Index);

/// <summary>A member of a hierarchy: a value of a level, all of them together, a measure, or one a query calculates.</summary>
sealed class Member
{
    public readonly Hierarchy Hierarchy;
    public readonly int Depth;

    /// <summary>The member above; null for the first.</summary>
    public readonly Member? Parent;

    /// <summary>The code of its value in the column of its level.</summary>
    public readonly int Code;

    /// <summary>Whether it stands, in a hierarchy of several columns, for the keys that other tables have and this one does not.</summary>
    public readonly bool IsUnknown;

    public readonly MeasureOf? Measure;
    public readonly Calculated? Calculated;

    readonly string? given;

    /// <summary>Where it stands among all members of its hierarchy, and where those below it end; known as soon as the members were asked for.</summary>
    internal int Start, End;

    /// <summary>Its place among the members of its level.</summary>
    internal int Place;

    /// <summary>All members of a hierarchy together.</summary>
    public Member(Hierarchy hierarchy, string name) => (Hierarchy, given) = (hierarchy, name);

    public Member(Hierarchy hierarchy, int depth, Member parent, int code, bool unknown) =>
        (Hierarchy, Depth, Parent, Code, IsUnknown) = (hierarchy, depth, parent, code, unknown);

    public Member(Hierarchy measures, string name, MeasureOf measure) => (Hierarchy, given, Measure) = (measures, name, measure);

    /// <summary>A member a query calculates; it stands behind those of the level it was given a parent for, else beside (All) (measured).</summary>
    public Member(Hierarchy hierarchy, string name, Member? parent, Calculated calculated)
    {
        (Hierarchy, given, Parent, Calculated) = (hierarchy, name, parent, calculated);
        Depth = parent == null ? 0 : parent.Depth + 1;
    }

    public Level Level => Hierarchy.Levels[Depth];

    public bool IsAll => Depth == 0 && !Hierarchy.IsMeasures && Calculated == null;

    /// <summary>Whether it is a value of a column.</summary>
    public bool IsValue => Depth > 0 && Calculated == null;

    /// <summary>The value it stands for; a blank for those without one.</summary>
    public ModelValue Value => IsValue ? Level.Column!.Values[Code] : given != null ? ModelValue.Of(given) : ModelValue.Blank;

    /// <summary>What it is called: a value as the language writes it, without the format of its column (measured: "0,35", "05.01.2023", "True").</summary>
    public string Name => given ?? DaxFormat.Show(Value, "", Hierarchy.Cube.Culture);

    /// <summary>What is shown for it: the value in the format of its column; nothing for blanks and texts without a letter.</summary>
    public string? Caption => given ?? (Value.IsBlank || Value.Kind == ModelValue.TextKind && Value.Text.Length == 0 ? null : DaxFormat.Show(Value, Level.Column!.Model?.Format ?? "", Hierarchy.Cube.Culture));

    /// <summary>
    /// What names it for good: [Dates].[Year].&amp;[2023]. In a hierarchy of several columns the name begins with the member's own level where a value has
    /// only one parent, else with the first level and the keys of all: [Dates].[Calendar].[Year].&amp;[2022].&amp;[Q1].
    /// </summary>
    public string UniqueName
    {
        get
        {
            if (unique != null)
                return unique;
            if (Calculated != null)
                return unique = (Parent == null ? Hierarchy.UniqueName : Parent.UniqueName) + "." + Cube.Bracket(given!);
            if (!IsValue)
                return unique = Hierarchy.UniqueName + "." + Cube.Bracket(given!);
            if (!Hierarchy.IsMade)
                return unique = Hierarchy.UniqueName + "." + Key(Value);
            if (Depth == 1 || Hierarchy.IsNatural)
                return unique = Level.UniqueName + "." + Key(Value);
            return unique = Parent!.UniqueName + "." + Key(Value);
        }
    }

    string? unique;

    /// <summary>A value as a key: &amp;[2023]; & alone for a blank.</summary>
    internal static string Key(in ModelValue value) => value.IsBlank ? "&" : "&" + Cube.Bracket(KeyText(value));

    /// <summary>
    /// A value in the notation of keys: numbers with a point, those with decimals and fractions in one place before it and with a power of ten where it
    /// is not zero (measured in a column of decimal numbers: 0.1 is 1.E-1, 75 is 7.5E1, 7 is 7., 2.5 stays), dates as 2023-01-05T00:00:00.
    /// </summary>
    public static string KeyText(in ModelValue value)
    {
        switch (value.Kind)
        {
            case ModelValue.DecimalKind:
            {
                var number = value.Number;
                if (number == 0 || !double.IsFinite(number))
                    return number.ToString("R", CultureInfo.InvariantCulture);
                var text = number.ToString("E16", CultureInfo.InvariantCulture);
                // The shortest digits that read as the same number; there is always a point (measured: 7 is "7.").
                for (var digits = 0; digits <= 16; digits++)
                {
                    var shorter = number.ToString("E" + digits.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
                    if (double.Parse(shorter, CultureInfo.InvariantCulture) == number)
                    {
                        text = shorter;
                        break;
                    }
                }
                var at = text.IndexOf('E', StringComparison.Ordinal);
                var power = int.Parse(text.AsSpan(at + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
                var mantissa = text[..at];
                if (!mantissa.Contains('.', StringComparison.Ordinal))
                    mantissa += ".";
                return power == 0 ? mantissa : $"{mantissa}E{power.ToString(CultureInfo.InvariantCulture)}";
            }
            case ModelValue.MoneyKind:
                return (value.Whole / 10000m).ToString("0.####", CultureInfo.InvariantCulture);
            case ModelValue.DateKind:
            {
                var (day, seconds) = DaxDates.Parts(value.Number);
                return day.AddSeconds(seconds).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);
            }
            case ModelValue.LogicalKind:
                return value.Logical ? "True" : "False";
            case ModelValue.BinaryKind:
                return Convert.ToHexString(value.Bytes);
            default:
                return value.ToString();
        }
    }

    // ---- What stands around it

    /// <summary>The members one level below.</summary>
    public ReadOnlySpan<Member> Children => Calculated != null || Hierarchy.IsMeasures || Depth + 1 >= Hierarchy.Levels.Length ? [] : Below(Depth + 1);

    /// <summary>Those below it on a level, in their order.</summary>
    public ReadOnlySpan<Member> Below(int depth)
    {
        if (Calculated != null || depth < Depth || depth >= Hierarchy.Levels.Length)
            return [];
        var level = Hierarchy.At(depth);
        var (from, to) = (At(level, Start), At(level, End));
        return level.AsSpan(from, to - from);

        // The first of the level that stands at a place among all members or behind it.
        static int At(Member[] level, int start)
        {
            var (low, high) = (0, level.Length);
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (level[middle].Start < start)
                    low = middle + 1;
                else
                    high = middle;
            }
            return low;
        }
    }

    /// <summary>Whether another is this one or stands below it.</summary>
    public bool Holds(Member other)
    {
        for (var at = other; at != null; at = at.Parent)
        {
            if (at == this)
                return true;
        }
        return false;
    }

    /// <summary>The member of a level above it, or itself; null where the level is below.</summary>
    public Member? Above(int depth)
    {
        var at = this;
        while (at != null && at.Depth > depth)
            at = at.Parent;
        return at?.Depth == depth ? at : null;
    }

    public override string ToString() => UniqueName;
}
