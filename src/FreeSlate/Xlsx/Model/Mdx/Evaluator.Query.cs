namespace FreeSlate.Xlsx.Model.Mdx;

// Whole queries: SELECT with its axes, over an inner query and under WHERE.
sealed partial class Evaluator
{
    /// <summary>How many cells a query may have.</summary>
    const int MostCells = 10_000_000;

    public MdxResult Run(string text)
    {
        var query = Parser.Query(text);
        foreach (var definition in query.Definitions)
            Collect(definition.Formula);
        for (var inner = query; inner != null; inner = inner.From)
        {
            Collect(inner.Where);
            foreach (var axis in inner.Axes)
            {
                Collect(axis.Set);
                Collect(axis.Having);
            }
        }
        foreach (var definition in query.Definitions)
            Define(definition);
        foreach (var definition in query.Definitions)
            Check(definition.Formula);
        foreach (var axis in query.Axes)
        {
            Check(axis.Set);
            Check(axis.Having);
            foreach (var property in axis.Properties)
            {
                if (Notation.Property(property) == null)
                    throw Missing($"There is no property {property}.", -1);
            }
        }
        Check(query.Where);
        // First what the query in FROM leaves, then WHERE, then the axes under both.
        Root = query.From == null ? new Context(cube) : Within(query.From);
        CheckCube(query);
        Show(Root);
        var used = new List<Hierarchy>();
        if (query.Where != null)
        {
            var before = Root;
            var set = SetOf(query.Where);
            Slice(set, used);
            // WHERE without a member empties all cells and hides no member (measured).
            if (set.Count == 0)
                Show(before);
            else
                Show(Root);
        }
        // What sets were found to have before WHERE was known holds no longer.
        foreach (var named in namedSets.Values)
            named.Set = null;
        axes = new TupleSet?[query.Axes.Length];
        for (var i = 0; i < axes.Length; i++)
        {
            var set = SetOf(query.Axes[i].Set);
            foreach (var hierarchy in set.Hierarchies)
            {
                if (used.Contains(hierarchy))
                    throw new MdxException($"The hierarchy {hierarchy.UniqueName} is on two axes, or on one and in WHERE.");
            }
            used.AddRange(set.Hierarchies);
            axes[i] = set;
        }
        var found = Array.ConvertAll(axes, a => a!);
        var cells = Grid(found);
        // An axis with NON EMPTY has only tuples with a value somewhere in the whole of the query.
        if (Array.Exists(query.Axes, a => a.NonEmpty))
            (found, cells) = Filled(found, cells, Array.ConvertAll(query.Axes, a => a.NonEmpty));
        for (var i = 0; i < found.Length; i++)
        {
            if (query.Axes[i].Having is not { } having)
                continue;
            var places = new Place[found[i].Count];
            for (var t = 0; t < places.Length; t++)
                places[t] = new Place(Root.Meet(found[i][t]), null, null);
            var condition = Values(having, places);
            var kept = Enumerable.Range(0, places.Length).Where(t => condition[t].Error is { } error ? throw error : ToTruth(condition[t])).ToArray();
            (found, cells) = Picked(found, cells, i, kept);
        }
        return Written(query, found, cells);
    }

    /// <summary>Goes over to showing what is there under a cell's filters.</summary>
    void Show(Context cell)
    {
        onAxes = shown = cell.Filters.Length == 0 ? free : new Existence(cube, cell.Filters);
        settledOnAxes = new(ReferenceEqualityComparer.Instance);
    }

    static void CheckCube(Select query)
    {
        if (query.From == null && !Cube.Same(query.Cube!, Cube.Name))
            throw Missing($"There is no cube {Cube.Bracket(query.Cube!)}.", -1);
    }

    /// <summary>A set of a query as it stands: under what is shown at the moment.</summary>
    TupleSet SetOf(Node node)
    {
        var set = Sets(node, [Start])[0];
        return set.Error == null ? set.Set! : throw set.Error;
    }

    /// <summary>What a query in FROM (…) leaves: the sets of its axes are filters. One of its own in turn restricts them.</summary>
    Context Within(Select inner)
    {
        if (inner.Definitions.Length > 0)
            throw new MdxException("Only the outer query can define members and sets.");
        var before = Root;
        var cell = inner.From == null ? new Context(cube) : Within(inner.From);
        CheckCube(inner);
        Root = cell;
        Show(cell);
        Node?[] sets = [.. inner.Axes.Select(a => a.Set), inner.Where];
        foreach (var node in sets)
        {
            Check(node);
            if (node != null)
                cell = cell.With(SetFilter.Of(cube, SetOf(node), FilterKind.Query, MostTuples));
        }
        Root = before;
        return cell;
    }

    /// <summary>Puts all cells under what WHERE says: members and sets as filters, a measure for those that name none.</summary>
    void Slice(TupleSet set, List<Hierarchy> used)
    {
        used.AddRange(set.Hierarchies);
        var at = Array.FindIndex(set.Hierarchies, h => h.IsMeasures);
        if (at >= 0)
        {
            var measure = set.Count == 0 ? null : set[0][at];
            for (var t = 1; t < set.Count; t++)
            {
                if (set[t][at] != measure)
                    throw new MdxException("WHERE can have one measure only.");
            }
            if (measure != null)
                Root = Root.To(measure);
        }
        // A member the query calculates stands for itself; it filters nothing.
        if (set.Count == 1 && Array.Exists(set[0].ToArray(), m => m.Calculated != null && !m.Hierarchy.IsMeasures))
        {
            Member[] plain = [.. set[0].ToArray().Where(m => m.Calculated == null && !m.Hierarchy.IsMeasures)];
            Member[] made = [.. set[0].ToArray().Where(m => m.Calculated != null && !m.Hierarchy.IsMeasures)];
            // But one that is nothing but Aggregate(set) filters as the set would: where it meets a tuple of an axis, the rows of both count. So
            // CUBEVALUE looks at sets. What the sets say about must not be said twice (all measured).
            var filters = new List<SetFilter?>();
            var hierarchies = new List<Hierarchy>();
            var left = new List<Member>();
            foreach (var member in made)
            {
                if (Aggregated(member, Root.To(made)) is not { Count: > 0 } of)
                {
                    left.Add(member);
                    continue;
                }
                foreach (var hierarchy in of.Hierarchies)
                {
                    if (hierarchies.Contains(hierarchy) || hierarchy != member.Hierarchy && used.Contains(hierarchy))
                        throw new MdxException($"The hierarchy {hierarchy.UniqueName} is in WHERE twice.");
                    hierarchies.Add(hierarchy);
                }
                filters.Add(SetFilter.Of(cube, of, FilterKind.Slicer, MostTuples));
                // A single tuple is as if it stood there itself, and none of its hierarchies may be on an axis.
                if (of.Count == 1)
                    used.AddRange(of.Hierarchies);
            }
            Root = Root.With(plain.Length == 0 ? null : SetFilter.Of(cube, TupleSet.Of(plain), FilterKind.Slicer, MostTuples)).To([.. left]);
            foreach (var filter in filters)
                Root = Root.With(filter);
            return;
        }
        Root = Root.With(SetFilter.Of(cube, set, FilterKind.Slicer, MostTuples));
    }

    /// <summary>The set of a member that is nothing but Aggregate(set); null for others, and where its set has it itself or another that is calculated.</summary>
    TupleSet? Aggregated(Member member, Context cell)
    {
        var node = member.Calculated!.Formula;
        while (node is TupleNode { Items: [var only] })
            node = only;
        if (node is not CallNode { Arguments: [{ } argument] } call || !call.Name.Equals("Aggregate", StringComparison.OrdinalIgnoreCase))
            return null;
        var before = shown;
        shown = null;
        try
        {
            if (Sets(argument, [new Place(cell, null, null)])[0] is not { Error: null, Set: { } set })
                return null;
            for (var i = 0; i < set.Count; i++)
            {
                foreach (var part in set[i])
                {
                    if (part.Calculated != null || part.Hierarchy.IsMeasures)
                        return null;
                }
            }
            return set;
        }
        finally
        {
            shown = before;
        }
    }

    /// <summary>Takes up a member or a set a query defines before SELECT.</summary>
    void Define(Definition definition)
    {
        var name = definition.Name[^1].Text ?? throw new MdxException("A name was expected.", definition.Position);
        if (definition.Set)
        {
            if (definition.Name.Length > 1 || !namedSets.TryAdd(name, new NamedSet(name, definition.Formula)))
                throw new MdxException($"The name {Cube.Bracket(name)} cannot be given to a set.", definition.Position);
            return;
        }
        // [Measures].[x], [x] alone, [Products].[Color].[x] and [Products].[Color].[All].[x]
        object of = cube.Measures;
        if (definition.Name.Length > 1)
        {
            of = First(definition.Name[0]);
            foreach (var segment in definition.Name[1..^1])
                of = Next(of, segment);
        }
        var parent = of as Member;
        var hierarchy = parent?.Hierarchy ?? of as Hierarchy ?? (of is Dimension dimension ? Only(dimension) : throw new MdxException("A member needs a hierarchy or a member it stands below.", definition.Position));
        double? order = null;
        if (definition.Properties.TryGetValue("SOLVE_ORDER", out var given))
        {
            Check(given);
            var value = Values(given, [Start])[0];
            order = value.Error == null ? Calculus.Number(value.Value, cube) : throw value.Error;
        }
        calculated.Add(new Member(hierarchy, name, hierarchy.IsMeasures ? null : parent, new Calculated(definition.Formula, order, definition.Properties, calculated.Count)));
    }

    // ------------------------------------------------------------------------------------------------- the cells

    /// <summary>The cells where the tuples of the axes meet, those of the first axis side by side.</summary>
    Result[] Grid(TupleSet[] sets)
    {
        var count = 1L;
        foreach (var set in sets)
            count = Math.Min(count * set.Count, long.MaxValue / int.MaxValue);
        if (count > MostCells)
            throw new MdxException($"The query has more than {MostCells} cells.") { IsLimit = true };
        // From the last axis to the first, so that each step has all cells of the one before.
        Context[] cells = [Root];
        for (var axis = sets.Length - 1; axis >= 0; axis--)
        {
            var set = sets[axis];
            var next = new Context[cells.Length * set.Count];
            for (var i = 0; i < cells.Length; i++)
            {
                for (var t = 0; t < set.Count; t++)
                    next[i * set.Count + t] = cells[i].Meet(set[t]);
            }
            cells = next;
        }
        return Cells(Array.ConvertAll(cells, c => new Place(c, null, null)));
    }

    /// <summary>Leaves out the tuples of some axes that have a value nowhere.</summary>
    static (TupleSet[] Sets, Result[] Cells) Filled(TupleSet[] sets, Result[] cells, bool[] which)
    {
        var seen = Array.ConvertAll(sets, s => new bool[s.Count]);
        for (var i = 0; i < cells.Length; i++)
        {
            if (cells[i].IsBlank)
                continue;
            var at = i;
            for (var axis = 0; axis < sets.Length; axis++)
            {
                seen[axis][at % sets[axis].Count] = true;
                at /= sets[axis].Count;
            }
        }
        for (var axis = 0; axis < sets.Length; axis++)
        {
            if (which[axis])
                (sets, cells) = Picked(sets, cells, axis, [.. Enumerable.Range(0, sets[axis].Count).Where(t => seen[axis][t])]);
        }
        return (sets, cells);
    }

    /// <summary>The cells for some tuples of an axis.</summary>
    static (TupleSet[] Sets, Result[] Cells) Picked(TupleSet[] sets, Result[] cells, int axis, int[] kept)
    {
        var count = sets[axis].Count;
        if (kept.Length == count)
            return (sets, cells);
        var width = 1;
        for (var a = 0; a < axis; a++)
            width *= sets[a].Count;
        var blocks = count == 0 || width == 0 ? 0 : cells.Length / (width * count);
        var left = new Result[width * kept.Length * blocks];
        for (var block = 0; block < blocks; block++)
        {
            for (var t = 0; t < kept.Length; t++)
                cells.AsSpan((block * count + kept[t]) * width, width).CopyTo(left.AsSpan((block * kept.Length + t) * width));
        }
        return ([.. sets.Select((s, a) => a == axis ? s.Pick(kept) : s)], left);
    }

    // ------------------------------------------------------------------------------------------------- what is given back

    MdxResult Written(Select query, TupleSet[] sets, Result[] cells)
    {
        var written = new MdxAxis[sets.Length];
        for (var i = 0; i < written.Length; i++)
        {
            var set = sets[i];
            var members = new Dictionary<Member, MdxMember>(ReferenceEqualityComparer.Instance);
            var tuples = new IReadOnlyList<MdxMember>[set.Count];
            var properties = query.Axes[i].Properties;
            for (var t = 0; t < tuples.Length; t++)
            {
                var tuple = new MdxMember[set.Width];
                for (var h = 0; h < tuple.Length; h++)
                    tuple[h] = Written(set[t][h], properties, members);
                tuples[t] = tuple;
            }
            written[i] = new MdxAxis([.. set.Hierarchies.Select(h => h.UniqueName)], tuples, properties);
        }
        // The format of a cell is that of its measure.
        var formats = new Dictionary<Member, string>(ReferenceEqualityComparer.Instance);
        var result = new MdxCell[cells.Length];
        for (var i = 0; i < result.Length; i++)
        {
            var (at, measure) = (i, Root.Measure);
            foreach (var set in sets)
            {
                foreach (var member in set[at % set.Count])
                    measure = member.Hierarchy.IsMeasures ? member : measure;
                at /= set.Count;
            }
            if (!formats.TryGetValue(measure ?? cube.NoMeasure, out var format))
                formats[measure ?? cube.NoMeasure] = format = FormatOf(measure ?? cube.NoMeasure);
            result[i] = new MdxCell(cells[i].Value, format, cells[i].Error);
        }
        return new MdxResult(written, result, cube.Culture);
    }

    string FormatOf(Member measure)
    {
        if (measure.Measure != null)
            return measure.Measure.Format;
        return measure.Calculated!.Properties.TryGetValue("FORMAT_STRING", out var format) && Values(format, [Start])[0] is { Error: null } text ? text.Value.Text : "";
    }

    static MdxMember Written(Member member, string[] properties, Dictionary<Member, MdxMember> known)
    {
        if (known.TryGetValue(member, out var written))
            return written;
        return known[member] = new MdxMember
        {
            UniqueName = member.UniqueName,
            Caption = member.Caption ?? "",
            Hierarchy = member.Hierarchy.UniqueName,
            Level = member.Hierarchy.IsMeasures ? member.Hierarchy.Levels[0].UniqueName : member.Level.UniqueName,
            Depth = member.Hierarchy.IsMeasures ? 0 : member.Depth,
            Value = Notation.Value(member),
            Parent = member.Parent == null ? null : Written(member.Parent, properties, known),
            Children = member.Children.Length,
            Properties = [.. properties.Select(p => Notation.Text(member, Notation.Property(p)!.Value))],
        };
    }
}
