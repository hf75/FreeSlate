using System.Globalization;
using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

// What names stand for, and what may stand behind them.
sealed partial class Evaluator
{
    /// <summary>The sets a query names before SELECT; each is calculated once, when it is first needed.</summary>
    readonly Dictionary<string, NamedSet> namedSets = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The sets that got a name where they stand.</summary>
    readonly Dictionary<string, Node> inlineSets = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The members a query calculates.</summary>
    readonly List<Member> calculated = [];

    sealed class NamedSet(string name, Node formula)
    {
        public readonly string Name = name;
        public readonly Node Formula = formula;
        public TupleSet? Set;
        public bool IsAsked;
    }

    /// <summary>A name of a set where it stands.</summary>
    sealed record SetName(string Name);

    /// <summary>What a path begins with, and how many of its parts that took: the others are functions.</summary>
    readonly record struct Bound(object Start, int Used);

    readonly Dictionary<PathNode, Bound> bounds = new(ReferenceEqualityComparer.Instance);

    static MdxException Missing(string what, int position) => new(what, position) { IsMissing = true };

    Bound Bind(PathNode node)
    {
        if (bounds.TryGetValue(node, out var known))
            return known;
        var segments = node.Segments;
        var start = First(segments[0]);
        var used = 1;
        for (; used < segments.Length && start is not SetName; used++)
        {
            var segment = segments[used];
            if (segment is { Quoted: false, Key: false } && Properties.ContainsKey(segment.Text!))
                break;
            start = Next(start, segment);
        }
        return bounds[node] = new Bound(start, used);
    }

    /// <summary>What the first name of a path is: a set of the query, a table, a measure, a hierarchy of any table, a level, a member (measured in this order).</summary>
    object First(Segment segment)
    {
        if (segment.Key)
            throw new MdxException("A key needs a level before it.", segment.Position);
        var name = segment.Text!;
        if (namedSets.ContainsKey(name) || inlineSets.ContainsKey(name))
            return new SetName(name);
        if (cube.Dimension(name) is { } dimension)
            return dimension.Table == null ? cube.Measures : dimension;
        if (Measure(name) is { } measure)
            return measure;
        if (Array.Find(cube.Hierarchies, h => Cube.Same(h.Name, name)) is { } hierarchy)
            return hierarchy;
        foreach (var made in cube.Hierarchies)
        {
            if (made.IsMade && Array.Find(made.Levels, l => l.Depth > 0 && Cube.Same(l.Name, name)) is { } level)
                return level;
        }
        // A member anywhere: in the hierarchies somebody made before those of the columns.
        foreach (var made in cube.Hierarchies.OrderBy(h => h.IsMade ? 0 : 1))
        {
            if (ByName(made, segment, false) is { } member)
                return member;
        }
        throw Missing($"The model has nothing called {Cube.Bracket(name)}.", segment.Position);
    }

    /// <summary>What a name or a key is behind something else.</summary>
    object Next(object before, Segment segment)
    {
        object? found = null;
        switch (before)
        {
            case Dimension dimension:
                if (segment.Key)
                    return Next(dimension.Default ?? throw Missing($"{dimension.UniqueName} has no columns.", segment.Position), segment);
                found = Array.Find(dimension.Hierarchies, h => Cube.Same(h.Name, segment.Text!));
                foreach (var made in found == null ? dimension.Hierarchies : [])
                    found ??= made.IsMade ? Array.Find(made.Levels, l => l.Depth > 0 && Cube.Same(l.Name, segment.Text!)) : null;
                foreach (var made in found == null ? dimension.Hierarchies.OrderBy(h => h.IsMade ? 0 : 1) : Enumerable.Empty<Hierarchy>())
                    found ??= ByName(made, segment, true);
                break;
            case Hierarchy { IsMeasures: true } measures:
                found = segment.Key ? null : Measure(segment.Text!) ?? (Cube.Same(segment.Text!, measures.Levels[0].Name) ? measures.Levels[0] : (object?)null);
                break;
            case Hierarchy hierarchy:
                found = segment.Key ? ByKey(hierarchy, 1, segment) : Array.Find(hierarchy.Levels, l => Cube.Same(l.Name, segment.Text!)) ?? (object?)ByName(hierarchy, segment, true);
                break;
            case Level { Hierarchy.IsMeasures: true }:
                found = segment.Key ? null : Measure(segment.Text!);
                break;
            case Level { Depth: 0 } level:
                found = !segment.Key && Cube.Same(segment.Text!, level.Hierarchy.All.Name) ? level.Hierarchy.All : null;
                break;
            case Level level:
                found = segment.Key ? ByKey(level.Hierarchy, level.Depth, segment) : ByName(level, segment) ?? Calculated(level.Hierarchy, segment.Text!);
                break;
            case Member member:
                found = Child(member, segment);
                break;
        }
        return found ?? throw Missing($"There is no {(segment.Key ? "&" : "")}{(segment.Text == null ? "" : Cube.Bracket(segment.Text))} in {before}.", segment.Position);
    }

    /// <summary>A measure by its name; what the query calculates goes before the model's.</summary>
    Member? Measure(string name) => Calculated(cube.Measures, name) ?? cube.Measure(name);

    Member? Calculated(Hierarchy hierarchy, string name) => calculated.Find(m => m.Hierarchy == hierarchy && Cube.Same(m.Name, name));

    /// <summary>A member of a hierarchy by its name: (All), one of the query, or the first with the value from the highest level down.</summary>
    Member? ByName(Hierarchy hierarchy, Segment segment, bool withAll)
    {
        if (segment.Key)
            return null;
        if (withAll && Cube.Same(segment.Text!, hierarchy.All.Name))
            return hierarchy.All;
        if (Calculated(hierarchy, segment.Text!) is { } made)
            return made;
        for (var depth = 1; depth < hierarchy.Levels.Length; depth++)
        {
            if (ByName(hierarchy.Levels[depth], segment) is { } member)
                return member;
        }
        return null;
    }

    Member? ByName(Level level, Segment segment) => Named(level.Column!, segment.Text!) is >= 0 and var code ? level.Hierarchy.First(level.Depth, code) : null;

    Member? ByKey(Hierarchy hierarchy, int depth, Segment segment) => depth < hierarchy.Levels.Length && Keyed(hierarchy.Levels[depth].Column!, segment.Text) is >= 0 and var code ? hierarchy.First(depth, code) : null;

    /// <summary>The member below another with a key or a name.</summary>
    Member? Child(Member member, Segment segment)
    {
        if (!segment.Key && Calculated(member.Hierarchy, segment.Text!) is { } made)
            return made;
        if (member.Hierarchy.IsMeasures || member.Calculated != null || member.Depth + 1 >= member.Hierarchy.Levels.Length)
            return null;
        var column = member.Hierarchy.Levels[member.Depth + 1].Column!;
        var code = segment.Key ? Keyed(column, segment.Text) : Named(column, segment.Text!);
        if (code < 0)
            return null;
        if (member.IsAll)
            return member.Hierarchy.First(1, code);
        foreach (var child in member.Children)
        {
            if (child.Code == code)
                return child;
        }
        return null;
    }

    /// <summary>The code of the value a key means in a column; -1 where the column has none.</summary>
    int Keyed(ColumnStore column, string? key) => key == null ? column.Find(ModelValue.Blank) : Key(column.Type, key) is { } value ? column.Find(value) : -1;

    /// <summary>
    /// The value a key means: whole numbers by their digits, also with zeros before them; decimal numbers with a point; dates as 2023-01-05T00:00:00 and
    /// nothing else; logical values as words or numbers; texts as they are.
    /// </summary>
    ModelValue? Key(DaxType type, string key)
    {
        // Not null itself, which could be meant as a text.
        ModelValue? nothing = default;
        switch (type)
        {
            case DaxType.Whole:
                return long.TryParse(key, NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out var whole) ? ModelValue.Of(whole) : nothing;
            case DaxType.Decimal:
                return double.TryParse(key, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? ModelValue.Of(number) : nothing;
            case DaxType.Currency:
            {
                // Excel writes amounts with a point and reads them in its language: 0.35 is none in German, where 0,35 is the amount and 1.000 a thousand
                // (measured). What is written as the engine writes amounts is taken for that here, so that names it gives can be read again.
                if (decimal.TryParse(key, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var amount) && Math.Abs(amount) < 900_000_000_000_000m
                    && Member.KeyText(ModelValue.OfMoney((long)(amount * 10000m))) == key)
                    return ModelValue.OfMoney((long)(amount * 10000m));
                return Conversion.TryPlain(key, cube.Culture, out var read) && Math.Abs(read) < 900_000_000_000_000 ? Conversion.Money(read) : nothing;
            }
            case DaxType.Date:
                return DateTime.TryParseExact(key, ["yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF"], CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
                    ? ModelValue.OfDate(DaxDates.Number(date)) : nothing;
            case DaxType.Logical:
                return key.Equals("true", StringComparison.OrdinalIgnoreCase) ? ModelValue.Of(true) : key.Equals("false", StringComparison.OrdinalIgnoreCase) ? ModelValue.Of(false)
                    : long.TryParse(key, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var logical) ? ModelValue.Of(logical != 0) : nothing;
            case DaxType.Text:
                return ModelValue.Of(key);
            default:
                return nothing;
        }
    }

    /// <summary>The code of the value a name means in a column, in the language of the model: [0,35], [29.02.2020], [True] (measured); -1 where there is none.</summary>
    int Named(ColumnStore column, string name)
    {
        switch (column.Type)
        {
            case DaxType.Text:
                return name.Length == 0 ? -1 : column.Find(ModelValue.Of(name));
            case DaxType.Whole or DaxType.Decimal or DaxType.Currency:
            {
                if (!Conversion.TryPlain(name, cube.Culture, out var number))
                    return -1;
                if (column.Type == DaxType.Decimal)
                    return column.Find(ModelValue.Of(number));
                if (Math.Abs(number) > 900_000_000_000_000)
                    return -1;
                return column.Type == DaxType.Currency ? column.Find(Conversion.Money(number)) : number == Math.Floor(number) ? column.Find(ModelValue.Of((long)number)) : -1;
            }
            case DaxType.Date:
                return !name.Contains('T', StringComparison.OrdinalIgnoreCase) && DaxDates.TryRead(name, cube.Culture, options.Now ?? DateTime.Now, out var days) ? column.Find(ModelValue.OfDate(days)) : -1;
            case DaxType.Logical:
                return name.Equals("true", StringComparison.OrdinalIgnoreCase) ? column.Find(ModelValue.Of(true)) : name.Equals("false", StringComparison.OrdinalIgnoreCase) ? column.Find(ModelValue.Of(false)) : -1;
            default:
                return -1;
        }
    }

    // ------------------------------------------------------------------------------------------------- paths

    Vector Path(PathNode node, Place[] at)
    {
        var bound = Bind(node);
        var (result, next) = (default(Vector), bound.Used);
        if (bound.Start is SetName name)
        {
            // [set].Current is the tuple a function goes through it is at.
            if (next < node.Segments.Length && node.Segments[next] is { Quoted: false, Key: false, Text: { } word } && (Cube.Same(word, "Current") || Cube.Same(word, "CurrentOrdinal")))
            {
                next++;
                result = Each(at, false, [], (i, _) =>
                {
                    var loop = at[i].Loop;
                    while (loop != null && !(loop.Name != null && Cube.Same(loop.Name, name.Name)))
                        loop = loop.Outer;
                    if (loop == null)
                        throw new MdxException($"Nothing goes through the set {Cube.Bracket(name.Name)} here.", node.Position);
                    return word.Length > 7 ? Result.Of(ModelValue.Of((long)loop.Index + 1)) : loop.Set.Width == 1 ? Result.Of(loop.Set[loop.Index][0]) : Result.Of(loop.Set[loop.Index].ToArray());
                });
            }
            else
                result = namedSets.TryGetValue(name.Name, out var named) ? Vector.Same(Result.Of(SetOf(named))) : Evaluate(inlineSets[name.Name], at);
        }
        else
        {
            result = Vector.Same(bound.Start switch
            {
                Member member => Result.Of(member),
                Level level => Result.Of(level),
                Hierarchy hierarchy => Result.Of(hierarchy),
                _ => Result.Of((Dimension)bound.Start),
            });
        }
        for (; next < node.Segments.Length; next++)
        {
            var segment = node.Segments[next];
            if (segment is { Quoted: false, Key: false } && Properties.TryGetValue(segment.Text!, out var property))
                result = property(this, result, null, at);
            else
            {
                result = Each(at, true, [result], (i, a) => Result.Of((a[0].IsNone ? null : a[0].Member is { } member ? Child(member, segment) : null)
                    ?? throw Missing($"There is no {(segment.Key ? "&" : "")}{Cube.Bracket(segment.Text ?? "")} here.", segment.Position)));
            }
        }
        return result;
    }

    /// <summary>What stands with its arguments behind something: x.Lag(1), x.Item(0), and x.Name behind an expression.</summary>
    Vector Part(MemberNode node, Place[] at) => Properties.TryGetValue(node.Name, out var property) ? property(this, Evaluate(node.Of, at), node.Arguments, at)
        : throw Missing($"There is no function {node.Name}.", node.Position);

    /// <summary>A set of the query: what it has under WHERE and the inner query, whoever asks for it.</summary>
    TupleSet SetOf(NamedSet named)
    {
        if (named.Set != null)
            return named.Set;
        if (named.IsAsked)
            throw new MdxException($"The set {Cube.Bracket(named.Name)} needs itself.");
        named.IsAsked = true;
        var before = shown;
        try
        {
            shown = onAxes;
            Place[] at = [Start];
            var set = Sets(named.Formula, at)[0];
            return named.Set = set.Error == null ? set.Set! : throw set.Error;
        }
        finally
        {
            shown = before;
            named.IsAsked = false;
        }
    }

    /// <summary>What the axes and the named sets of the query show; null while there is none.</summary>
    Existence? onAxes;

    /// <summary>What a set is called where a function goes through it.</summary>
    static string? NameOf(Node node) => node switch
    {
        NamedNode named => named.Name,
        PathNode { Segments: [{ Key: false, Text: { } name }] } => name,
        SetNode { Items: [var only] } => NameOf(only),
        TupleNode { Items: [var only] } => NameOf(only),
        _ => null,
    };

    // ------------------------------------------------------------------------------------------------- what can be known before anything is calculated

    /// <summary>
    /// Looks through an expression for names the model does not have, functions there are none of, and wrong numbers of arguments: with one of these
    /// nothing of a query is calculated, wherever it stands.
    /// </summary>
    void Check(Node? node)
    {
        if (node == null)
            return;
        Enter();
        switch (node)
        {
            case PathNode path:
            {
                var bound = Bind(path);
                for (var i = bound.Used; i < path.Segments.Length; i++)
                {
                    if (path.Segments[i] is { Quoted: false, Key: false } segment && !Properties.ContainsKey(segment.Text!))
                        throw Missing($"There is no function {segment.Text}.", segment.Position);
                }
                break;
            }
            case NamedNode named:
                Check(named.Of);
                break;
            case SetNode set:
                Array.ForEach(set.Items, Check);
                break;
            case TupleNode tuple:
                Array.ForEach(tuple.Items, Check);
                break;
            case CallNode call:
            {
                if (!Functions.TryGetValue(call.Name, out var function))
                    throw Missing($"There is no function {call.Name}.", call.Position);
                if (call.Arguments.Length < function.Least || call.Arguments.Length > function.Most)
                    throw new MdxException($"{call.Name} has a wrong number of arguments.", call.Position);
                for (var i = 0; i < call.Arguments.Length; i++)
                {
                    if (!IsWord(call.Arguments[i]))
                        Check(call.Arguments[i]);
                }
                break;
            }
            case MemberNode part:
                Check(part.Of);
                if (!Properties.ContainsKey(part.Name))
                    throw Missing($"There is no function {part.Name}.", part.Position);
                foreach (var argument in part.Arguments ?? [])
                {
                    if (!IsWord(argument))
                        Check(argument);
                }
                break;
            case BinaryNode binary:
                Check(binary.Left);
                Check(binary.Right);
                break;
            case NegateNode negate:
                Check(negate.Of);
                break;
            case NotNode not:
                Check(not.Of);
                break;
            case ExistingNode existing:
                Check(existing.Of);
                break;
            case CaseNode choice:
                Check(choice.Of);
                foreach (var (when, then) in choice.Cases)
                {
                    Check(when);
                    Check(then);
                }
                Check(choice.Otherwise);
                break;
        }
        depth--;
    }

    /// <summary>Collects the names sets get where they stand, for all of an expression.</summary>
    void Collect(Node? node)
    {
        if (node == null)
            return;
        Enter();
        switch (node)
        {
            case NamedNode named:
                inlineSets[named.Name] = named.Of;
                Collect(named.Of);
                break;
            case SetNode set:
                Array.ForEach(set.Items, Collect);
                break;
            case TupleNode tuple:
                Array.ForEach(tuple.Items, Collect);
                break;
            case CallNode call:
                Array.ForEach(call.Arguments, Collect);
                break;
            case MemberNode part:
                Collect(part.Of);
                Array.ForEach(part.Arguments ?? [], Collect);
                break;
            case BinaryNode binary:
                Collect(binary.Left);
                Collect(binary.Right);
                break;
            case NegateNode negate:
                Collect(negate.Of);
                break;
            case NotNode not:
                Collect(not.Of);
                break;
            case ExistingNode existing:
                Collect(existing.Of);
                break;
            case CaseNode choice:
                Collect(choice.Of);
                foreach (var (when, then) in choice.Cases)
                {
                    Collect(when);
                    Collect(then);
                }
                Collect(choice.Otherwise);
                break;
        }
        depth--;
    }

    /// <summary>Words that say how a function works: BDESC, SELF_AND_AFTER, EXCLUDEEMPTY. The model may have something of the same name, if in brackets.</summary>
    static readonly HashSet<string> words = new(StringComparer.OrdinalIgnoreCase)
    {
        "ASC", "DESC", "BASC", "BDESC", "ALL", "SELF", "AFTER", "BEFORE", "BEFORE_AND_AFTER", "SELF_AND_AFTER", "SELF_AND_BEFORE", "SELF_BEFORE_AFTER", "LEAVES",
        "POST", "PRE", "RECURSIVE", "INCLUDE_CALC_MEMBERS", "CONSTRAINED", "TYPED", "EXCLUDEEMPTY", "INCLUDEEMPTY",
    };

    static bool IsWord(Node? node) => node is PathNode { Segments: [{ Quoted: false, Key: false, Text: { } word }] } && words.Contains(word);

    /// <summary>The word an argument is; null for all others.</summary>
    static string? Word(Node?[] arguments, int index) => index < arguments.Length && IsWord(arguments[index]) ? ((PathNode)arguments[index]!).Segments[0].Text!.ToUpperInvariant() : null;
}
