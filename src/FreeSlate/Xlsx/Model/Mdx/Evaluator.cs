using System.Runtime.CompilerServices;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>What an expression comes to in several places at once; one result for all of them where the place does not matter.</summary>
readonly struct Vector(Result[] items, bool isFixed)
{
    /// <summary>Whether it is the same everywhere.</summary>
    public readonly bool IsFixed = isFixed;

    public Result this[int index] => items[items.Length == 1 ? 0 : index];

    public static Vector Same(in Result result) => new([result], true);

    public static Vector Of(Result[] items) => new(items, false);
}

/// <summary>
/// Calculates expressions and queries in MDX over a cube. All of an expression is calculated for many places at once - the cells of a query, the
/// members a function goes through - so that the measures of all of them are asked of the model in one go.
/// </summary>
sealed partial class Evaluator
{
    /// <summary>How deep expressions and calculated members may need each other, and how many tuples a set may have.</summary>
    const int Deepest = 3000, MostTuples = 5_000_000;

    readonly Cube cube;
    readonly DaxOptions options;

    /// <summary>What stands together in the tables, whatever a query filters.</summary>
    readonly Existence free;

    /// <summary>
    /// What a query shows: on its axes and in its named sets every set has at once only what is there under WHERE and the inner query. Null where cells
    /// are calculated: there sets have all their members (measured).
    /// </summary>
    Existence? shown;

    /// <summary>What does not depend on the place: calculated once. Sets on axes are others than those in cells.</summary>
    readonly Dictionary<Node, Result> settledInCells = new(ReferenceEqualityComparer.Instance);

    Dictionary<Node, Result> settledOnAxes = new(ReferenceEqualityComparer.Instance);

    int depth;

    public Evaluator(Cube cube, DaxOptions options)
    {
        (this.cube, this.options) = (cube, options);
        free = new Existence(cube, []);
        Root = new Context(cube);
    }

    /// <summary>The cell everything starts from: no member but what WHERE and the inner query say.</summary>
    public Context Root { get; private set; }

    Place Start => new(Root, null, null);

    // ------------------------------------------------------------------------------------------------- expressions

    /// <summary>What an expression comes to in some places.</summary>
    Vector Evaluate(Node node, Place[] at)
    {
        if (at.Length == 0)
            return Vector.Same(Result.Blank);
        var settled = shown == null ? settledInCells : settledOnAxes;
        if (settled.TryGetValue(node, out var known))
            return Vector.Same(known);
        Enter();
        try
        {
            Vector result;
            try
            {
                result = node switch
                {
                    NumberNode number => Vector.Same(Result.Of(number.Value)),
                    TextNode text => Vector.Same(Result.Of(ModelValue.Of(text.Text))),
                    NullNode => Vector.Same(Result.Blank),
                    PathNode path => Path(path, at),
                    SetNode set => Braces(set, at),
                    TupleNode tuple => Parentheses(tuple, at),
                    CallNode call => Call(call, at),
                    MemberNode part => Part(part, at),
                    BinaryNode binary => Binary(binary, at),
                    NegateNode negate => Negate(negate, at),
                    NotNode not => Each(at, true, [Values(not.Of, at)], (i, a) => Result.Of(ModelValue.Of(!ToTruth(a[0])))),
                    ExistingNode existing => Existing(existing, at),
                    NamedNode named => Evaluate(named.Of, at),
                    CaseNode choice => Case(choice, at),
                    _ => throw new MdxException("The expression cannot be calculated.", node.Position),
                };
            }
            catch (MdxException e) when (!e.IsLimit)
            {
                result = Vector.Same(Result.Of(e));
            }
            if (result.IsFixed)
                settled[node] = result[0];
            return result;
        }
        finally
        {
            depth--;
        }
    }

    void Enter()
    {
        if (++depth > Deepest || !RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            depth--;
            throw new MdxException("The expression needs itself too deep.") { IsLimit = true };
        }
        options.Cancellation.ThrowIfCancellationRequested();
    }

    /// <summary>
    /// Calculates something for each place out of its arguments; once for all where these are the same everywhere and nothing else matters.
    /// </summary>
    /// <param name="pure">Whether the result depends on the arguments alone.</param>
    static Vector Each(Place[] at, bool pure, Vector[] arguments, Func<int, Result[], Result> make)
    {
        var values = new Result[arguments.Length];
        if (pure && Array.TrueForAll(arguments, a => a.IsFixed && a[0].Hierarchy == null && a[0].Dimension == null))
            return Vector.Same(Make(0));
        var results = new Result[at.Length];
        for (var i = 0; i < results.Length; i++)
            results[i] = Make(i);
        return Vector.Of(results);

        Result Make(int i)
        {
            for (var a = 0; a < arguments.Length; a++)
            {
                values[a] = arguments[a][i];
                if (values[a].Error is { } error)
                    return Result.Of(error);
            }
            try
            {
                return make(i, values);
            }
            catch (MdxException e) when (!e.IsLimit)
            {
                return Result.Of(e);
            }
            catch (DaxException e) when (e.Error != DaxError.Limit)
            {
                return Result.Of(new MdxException(e.Message, -1, e));
            }
        }
    }

    // ------------------------------------------------------------------------------------------------- what a result can be taken for

    /// <summary>The member that is meant: itself, the only one of a tuple, the current one of a hierarchy. Null where there is none.</summary>
    static Member? ToMember(in Result result, in Place at)
    {
        if (result.Member is { } member)
            return member;
        if (result.IsNone || result.IsBlank)
            return null;
        if (result.Hierarchy is { } hierarchy)
            return at.Cell.Current(hierarchy);
        if (result.Dimension is { } dimension)
            return at.Cell.Current(Only(dimension));
        if (result.Tuple is { } tuple)
            return tuple.Length == 1 ? tuple[0] : throw new MdxException("A member was expected, and this is a tuple of several.");
        throw result.Error ?? new MdxException("A member was expected.");
    }

    /// <summary>The hierarchy of a dimension that has a single one; of others it has to be named.</summary>
    static Hierarchy Only(Dimension dimension) => dimension.Hierarchies.Length == 1 ? dimension.Hierarchies[0]
        : throw new MdxException($"{dimension.UniqueName} has several hierarchies: one of them has to be named.");

    /// <summary>The tuple that is meant; null where a member of it is none.</summary>
    static Member[]? ToTuple(in Result result, in Place at)
    {
        if (result.Tuple is { } tuple)
            return tuple;
        return ToMember(result, at) is { } member ? [member] : null;
    }

    /// <summary>The set that is meant: a member or a tuple is one with itself, a level has its members.</summary>
    TupleSet ToSet(in Result result, in Place at)
    {
        TupleSet set;
        if (result.Set is { } given)
            set = given;
        else if (result.Level is { } level)
            set = TupleSet.Of(level.Hierarchy, level.Members);
        else if (result.IsNone || result.IsBlank)
            return TupleSet.Empty;
        else if (result.IsValue)
            throw new MdxException("A set was expected, and this is a value.");
        else
            set = ToTuple(result, at) is { } tuple ? TupleSet.Of(tuple) : TupleSet.Empty;
        return Shown(set);
    }

    /// <summary>A set without the tuples no row has, and on an axis without what the query does not show.</summary>
    TupleSet Shown(TupleSet set) => (shown ?? free).Of(set);

    Vector Sets(Node node, Place[] at) => Sets(Evaluate(node, at), at);

    Vector Sets(Vector found, Place[] at) => Each(at, true, [found], (i, a) => Result.Of(ToSet(a[0], at[i])));

    static Hierarchy ToHierarchy(in Result result) => result.Hierarchy ?? result.Level?.Hierarchy ?? result.Member?.Hierarchy
        ?? (result.Dimension is { } dimension ? Only(dimension) : null) ?? throw result.Error ?? new MdxException("A hierarchy was expected.");

    // ------------------------------------------------------------------------------------------------- values

    /// <summary>What an expression is worth in some places: members, tuples and hierarchies have the values of their cells.</summary>
    Vector Values(Node node, Place[] at) => Values(Evaluate(node, at), at);

    Vector Values(Vector found, Place[] at)
    {
        if (at.Length == 0 || found.IsFixed && (found[0].IsValue || found[0].Error != null))
            return found;
        var results = new Result[at.Length];
        List<Place>? asked = null;
        List<int>? askedBy = null;
        for (var i = 0; i < results.Length; i++)
        {
            var result = found[i];
            if (result.IsValue || result.Error != null)
            {
                results[i] = result;
                continue;
            }
            try
            {
                if (result.Set != null || result.Level != null)
                    throw new MdxException("A value was expected, and this is a set.");
                // The value of no member is empty, and that of a tuple with none.
                if (ToTuple(result, at[i]) is not { } tuple)
                    continue;
                (asked ??= []).Add(at[i].At(at[i].Cell.To(tuple)));
                (askedBy ??= []).Add(i);
            }
            catch (MdxException e) when (!e.IsLimit)
            {
                results[i] = Result.Of(e);
            }
        }
        if (asked != null)
        {
            var cells = Cells([.. asked]);
            for (var i = 0; i < cells.Length; i++)
                results[askedBy![i]] = cells[i];
        }
        return Vector.Of(results);
    }

    /// <summary>For places that go through sets: a place for each tuple, one set behind the other.</summary>
    /// <param name="Start">Where in the list those of each set begin; one more for the end.</param>
    readonly record struct Flat(Place[] Places, int[] Start);

    /// <summary>The places at the tuples of sets: what a function that goes through a set calculates its other argument in.</summary>
    Flat Through(Node of, Vector sets, Place[] at)
    {
        var name = NameOf(of);
        var start = new int[at.Length + 1];
        long count = 0;
        for (var i = 0; i < at.Length; i++)
        {
            start[i] = (int)count;
            count += sets[i].Set?.Count ?? 0;
            if (count > MostTuples)
                throw new MdxException($"The expression goes through more than {MostTuples} members.") { IsLimit = true };
        }
        start[^1] = (int)count;
        var places = new Place[count];
        for (var i = 0; i < at.Length; i++)
        {
            if (sets[i].Set is not { } set)
                continue;
            for (var t = 0; t < set.Count; t++)
                places[start[i] + t] = new Place(at[i].Cell.To(set[t]), new Loop(name, set, t, at[i].Loop), at[i].Caller);
        }
        return new Flat(places, start);
    }

    /// <summary>The values of an expression, or of the measure there is, at the tuples of sets.</summary>
    (Result[] Values, int[] Start) Along(Node of, Vector sets, Node? expression, Place[] at)
    {
        var flat = Through(of, sets, at);
        if (expression == null)
            return (Cells(flat.Places), flat.Start);
        var values = Values(expression, flat.Places);
        var all = new Result[flat.Places.Length];
        for (var i = 0; i < all.Length; i++)
            all[i] = values[i];
        return (all, flat.Start);
    }

    // ------------------------------------------------------------------------------------------------- { }, ( ) and choices

    Vector Braces(SetNode node, Place[] at)
    {
        if (node.Items.Length == 1)
            return Sets(node.Items[0], at);
        var items = Array.ConvertAll(node.Items, item => Evaluate(item, at));
        return Each(at, true, items, (i, a) =>
        {
            // Tuples stay as often as they are named (measured).
            var set = new TupleSet.Builder(MostTuples);
            foreach (var item in a)
                set.AddRange(ToSet(item, at[i]));
            return Result.Of(Shown(set.Finish()));
        });
    }

    Vector Parentheses(TupleNode node, Place[] at)
    {
        if (node.Items.Length == 1)
            return Evaluate(node.Items[0], at);
        var items = Array.ConvertAll(node.Items, item => Evaluate(item, at));
        return Each(at, true, items, (i, a) =>
        {
            // Filters may be written as a tuple of sets: WHERE ({…},{…}).
            if (allowSets && Array.Exists(a, item => item.Set != null || item.Level != null))
                return Result.Of(Array.ConvertAll(a, item => ToSet(item, at[i])).Aggregate((x, y) => Shown(Cross(x, y))));
            var members = new List<Member>(a.Length);
            foreach (var item in a)
            {
                if (item.Set != null || item.Level != null)
                    throw new MdxException("A tuple has members, no sets.", node.Position);
                if (ToTuple(item, at[i]) is not { } tuple)
                    return Result.None;
                foreach (var member in tuple)
                {
                    if (members.Exists(m => m.Hierarchy == member.Hierarchy))
                        throw new MdxException($"The hierarchy {member.Hierarchy.UniqueName} is in the tuple twice.", node.Position) { IsTwice = true };
                    members.Add(member);
                }
            }
            return Result.Of([.. members]);
        });
    }

    /// <summary>Whether a tuple may have sets in it: in WHERE and in an inner query it may (measured).</summary>
    bool allowSets;

    /// <summary>Calculates for each place one of several expressions.</summary>
    /// <param name="choice">Which one, by its number; -1 for nothing.</param>
    Vector Choose(Node?[] expressions, int[] choice, Result[]? errors, Place[] at)
    {
        var results = new Result[at.Length];
        for (var e = 0; e < expressions.Length; e++)
        {
            var where = Enumerable.Range(0, at.Length).Where(i => choice[i] == e).ToArray();
            if (where.Length == 0 || expressions[e] is not { } expression)
                continue;
            var found = Evaluate(expression, where.Length == at.Length ? at : Array.ConvertAll(where, i => at[i]));
            for (var i = 0; i < where.Length; i++)
                results[where[i]] = found[i];
        }
        for (var i = 0; errors != null && i < results.Length; i++)
        {
            if (errors[i].Error != null)
                results[i] = errors[i];
        }
        return Vector.Of(results);
    }

    Vector Case(CaseNode node, Place[] at)
    {
        var choice = new int[at.Length];
        Array.Fill(choice, -1);
        var errors = new Result[at.Length];
        int[] open = [.. Enumerable.Range(0, at.Length)];
        Vector? compared = node.Of == null ? null : Values(node.Of, at);
        for (var c = 0; c < node.Cases.Length && open.Length > 0; c++)
        {
            var when = Values(node.Cases[c].When, Array.ConvertAll(open, i => at[i]));
            var left = new List<int>();
            for (var i = 0; i < open.Length; i++)
            {
                var (value, place) = (when[i], open[i]);
                try
                {
                    if ((value.Error ?? compared?[place].Error) is { } error)
                        errors[place] = Result.Of(error);
                    else if (compared is { } of ? Calculus.Compare(of[place].Value, value.Value, Operator.Equal, cube) : ToTruth(value))
                        choice[place] = c;
                    else
                        left.Add(place);
                }
                catch (MdxException e) when (!e.IsLimit)
                {
                    errors[place] = Result.Of(e);
                }
            }
            open = [.. left];
        }
        foreach (var i in open)
            choice[i] = node.Cases.Length;
        return Choose([.. node.Cases.Select(c => c.Then), node.Otherwise], choice, errors, at);
    }

    // ------------------------------------------------------------------------------------------------- operators

    Vector Binary(BinaryNode node, Place[] at)
    {
        switch (node.Operator)
        {
            case Operator.And or Operator.Or or Operator.Xor:
                return Each(at, true, [Values(node.Left, at), Values(node.Right, at)], (_, a) =>
                {
                    var (left, right) = (ToTruth(a[0]), ToTruth(a[1]));
                    return Result.Of(ModelValue.Of(node.Operator switch { Operator.And => left && right, Operator.Or => left || right, _ => left != right }));
                });
            case Operator.Is:
                return Each(at, true, [Evaluate(node.Left, at), Evaluate(node.Right, at)], (i, a) => Result.Of(ModelValue.Of(AreSame(a[0], a[1], at[i]))));
            case Operator.Range:
                return Each(at, true, [Evaluate(node.Left, at), Evaluate(node.Right, at)], (i, a) => Result.Of(Shown(Range(ToMember(a[0], at[i]), ToMember(a[1], at[i])))));
            case Operator.Add or Operator.Subtract or Operator.Multiply:
            {
                var (left, right) = (Evaluate(node.Left, at), Evaluate(node.Right, at));
                if (AnySet(left) || AnySet(right))
                {
                    return Each(at, true, [left, right], (i, a) =>
                    {
                        var (x, y) = (ToSet(a[0], at[i]), ToSet(a[1], at[i]));
                        return Result.Of(node.Operator switch
                        {
                            Operator.Multiply => Shown(Cross(x, y)),
                            Operator.Add => Together(x, y),
                            _ => Without(x, y, false),
                        });
                    });
                }
                return Each(at, true, [Values(left, at), Values(right, at)], (_, a) => Result.Of(Calculus.Of(node.Operator, a[0].Value, a[1].Value, cube)));

                bool AnySet(Vector vector)
                {
                    for (var i = 0; i < (vector.IsFixed ? 1 : at.Length); i++)
                    {
                        if (vector[i].Set != null || vector[i].Level != null)
                            return true;
                    }
                    return false;
                }
            }
            case Operator.Divide or Operator.Power:
                return Each(at, true, [Values(node.Left, at), Values(node.Right, at)], (_, a) => Result.Of(Calculus.Of(node.Operator, a[0].Value, a[1].Value, cube)));
            default:
                return Each(at, true, [Values(node.Left, at), Values(node.Right, at)], (_, a) => Result.Of(ModelValue.Of(Calculus.Compare(a[0].Value, a[1].Value, node.Operator, cube))));
        }
    }

    /// <summary>- before a set is the rest of its level (measured), before a value its opposite.</summary>
    Vector Negate(NegateNode node, Place[] at)
    {
        var found = Evaluate(node.Of, at);
        if (found.IsFixed && (found[0].Set != null || found[0].Level != null))
        {
            return Each(at, true, [found], (i, a) =>
            {
                var set = ToSet(a[0], at[i]);
                if (set.Count == 0)
                    return Result.Of(set);
                var first = set[0][0];
                return set.Width > 1 ? throw new MdxException("Only a set of members has a rest.") : Result.Of(Without(Shown(TupleSet.Of(first.Hierarchy, first.Level.Members)), set, false));
            });
        }
        return Each(at, true, [Values(found, at)], (_, a) => Result.Of(Calculus.Negative(a[0].Value, cube)));
    }

    /// <summary>IS: whether two are the same member, level or hierarchy, or nothing at all.</summary>
    static bool AreSame(in Result left, in Result right, in Place at)
    {
        if (IsNothing(left) || IsNothing(right))
            return IsNothing(left) == IsNothing(right);
        if (left.IsValue || right.IsValue)
            throw new MdxException("IS compares members, not values.");
        if (left.Level is { } level && right.Level is { } other)
            return level == other;
        if (left.Hierarchy is { } hierarchy && right.Hierarchy is { } second)
            return hierarchy == second;
        var (a, b) = (ToTuple(left, at), ToTuple(right, at));
        return a == null || b == null ? a == b : TupleSet.Same(a, b);

        static bool IsNothing(in Result result) => result.IsNone || result.IsBlank;
    }

    /// <summary>Whether a value counts as true: a number other than zero; nothing does not.</summary>
    static bool ToTruth(in Result result) => result.Value.Kind switch
    {
        0 => false,
        ModelValue.TextKind => throw new MdxException($"The text \"{result.Value.Text}\" is neither true nor false."),
        ModelValue.LogicalKind => result.Value.Logical,
        ModelValue.BinaryKind => throw new MdxException("Bytes are neither true nor false."),
        _ => result.Value.Number != 0,
    };

    /// <summary>A value as a number of things, cut off behind the point.</summary>
    int ToCount(in Result result)
    {
        var number = Calculus.Number(result.Value, cube);
        return double.IsNaN(number) ? 0 : (int)Math.Clamp(Math.Truncate(number), int.MinValue, int.MaxValue);
    }

    /// <summary>EXISTING: of a set what stands in a row with the current members, and with those of WHERE; the inner query does not count (measured).</summary>
    Vector Existing(ExistingNode node, Place[] at) =>
        Each(at, false, [Sets(node.Of, at)], (i, a) => Result.Of(Around(at[i].Cell).Of(a[0].Set!)));

    readonly Dictionary<Context, Existence> around = [];

    /// <summary>What stands in a row with the members of a cell.</summary>
    Existence Around(Context cell)
    {
        cell = cell.WithoutFilters(FilterKind.Query).Bare;
        if (!around.TryGetValue(cell, out var existence))
        {
            var filters = new List<SetFilter>(cell.Filters);
            for (var i = 0; i < cell.Places.Length; i++)
                filters.Add(SetFilter.Of(cube, cell.Places[i], cell.Codes[i]));
            around[cell] = existence = new Existence(cube, filters);
        }
        return existence;
    }
}
