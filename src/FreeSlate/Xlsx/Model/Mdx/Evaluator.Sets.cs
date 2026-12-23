namespace FreeSlate.Xlsx.Model.Mdx;

// The functions that give sets and members. What each does in the corners - ties, empty values, members twice, arguments left out - was measured
// (tests/corpus/xlsx/questions/cube/02).
sealed partial class Evaluator
{
    // ------------------------------------------------------------------------------------------------- what sets are made of

    TupleSet.Builder Build() => new(MostTuples);

    /// <summary>All tuples of one set with all of another.</summary>
    TupleSet Cross(TupleSet a, TupleSet b)
    {
        foreach (var hierarchy in a.Hierarchies)
        {
            if (Array.IndexOf(b.Hierarchies, hierarchy) >= 0)
                throw new MdxException($"The hierarchy {hierarchy.UniqueName} is on both sides.") { IsTwice = true };
        }
        Hierarchy[] hierarchies = [.. a.Hierarchies, .. b.Hierarchies];
        if ((long)a.Count * b.Count > MostTuples)
            throw new MdxException($"The set has more than {MostTuples} members.") { IsLimit = true };
        if (a.Count == 0 || b.Count == 0)
            return Build().Finish(hierarchies);
        var made = Build();
        var tuple = new Member[hierarchies.Length];
        for (var i = 0; i < a.Count; i++)
        {
            a[i].CopyTo(tuple);
            for (var j = 0; j < b.Count; j++)
            {
                b[j].CopyTo(tuple.AsSpan(a.Width));
                made.Add(tuple);
            }
        }
        return made.Finish();
    }

    /// <summary>One set behind the other.</summary>
    TupleSet Together(TupleSet a, TupleSet b)
    {
        if (a.Count == 0)
            return b;
        if (b.Count == 0)
            return a;
        var made = Build();
        made.AddRange(a);
        made.AddRange(b);
        return made.Finish();
    }

    /// <summary>A set without the tuples that came before.</summary>
    static TupleSet Distinct(TupleSet set)
    {
        var lookup = new TupleLookup(set);
        int[] kept = [.. Enumerable.Range(0, set.Count).Where(i => lookup.Find(set[i]) == i)];
        return kept.Length == set.Count ? set : set.Pick(kept);
    }

    /// <summary>The tuples of a set another one does not have.</summary>
    static TupleSet Without(TupleSet set, TupleSet other, bool all)
    {
        if (set.Count > 0 && other.Count > 0 && !set.Hierarchies.AsSpan().SequenceEqual(other.Hierarchies))
            throw new MdxException("The sets are of different hierarchies.");
        var lookup = new TupleLookup(other);
        var left = set.Pick([.. Enumerable.Range(0, set.Count).Where(i => lookup.Find(set[i]) < 0)]);
        return all ? left : Distinct(left);
    }

    /// <summary>a : b, the members of a level from one to the other, whichever comes first; to the end where one is NULL.</summary>
    static TupleSet Range(Member? from, Member? to)
    {
        if ((from ?? to) is not { } one)
            throw new MdxException("A range needs a member.");
        if (from != null && to != null && (from.Hierarchy != to.Hierarchy || from.Depth != to.Depth) || one.Calculated != null || (to ?? one).Calculated != null)
            throw new MdxException("A range goes from one member of a level to another.");
        var level = one.Hierarchy.IsMeasures ? one.Hierarchy.Members : one.Hierarchy.At(one.Depth);
        var (first, last) = (from == null ? 0 : Array.IndexOf(level, from), to == null ? level.Length - 1 : Array.IndexOf(level, to));
        if (first < 0 || last < 0)
            throw new MdxException("A range goes from one member of a level to another.");
        return first <= last ? TupleSet.Of(one.Hierarchy, level.AsSpan(first, last - first + 1)) : TupleSet.Of(one.Hierarchy, level.AsSpan(last, first - last + 1));
    }

    // ------------------------------------------------------------------------------------------------- the functions

    static void AddSets(Dictionary<string, Function> all)
    {
        // ---- Of members alone
        all["CrossJoin"] = new(1, int.MaxValue, (e, a, at) => Each(at, true, [.. a.Select((_, i) => e.Sets(Need(a, i), at))], (_, s) => Result.Of(s.Select(r => r.Set!).Aggregate((x, y) => e.Shown(e.Cross(x, y))))));
        // It shows nothing in a model of tables (measured).
        all["NonEmptyCrossJoin"] = new(1, int.MaxValue, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at)], (_, _) => Result.Of(TupleSet.Empty)));
        all["Union"] = new(1, int.MaxValue, (e, a, at) =>
        {
            var both = Word(a, a.Length - 1) == "ALL";
            return Each(at, true, [.. a.SkipLast(both ? 1 : 0).Select((_, i) => e.Sets(Need(a, i), at))], (_, s) =>
            {
                var union = s.Select(r => r.Set!).Aggregate(e.Together);
                return Result.Of(both ? union : Distinct(union));
            });
        });
        all["Except"] = new(2, 3, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at), e.Sets(Need(a, 1), at)], (_, s) => Result.Of(Without(s[0].Set!, s[1].Set!, Word(a, 2) == "ALL"))));
        all["Intersect"] = new(2, 3, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at), e.Sets(Need(a, 1), at)], (_, s) =>
        {
            var (set, lookup) = (s[0].Set!, new TupleLookup(s[1].Set!));
            var common = set.Pick([.. Enumerable.Range(0, set.Count).Where(i => lookup.Find(set[i]) >= 0)]);
            return Result.Of(Word(a, 2) == "ALL" ? common : Distinct(common));
        }));
        One("Distinct", (_, set) => Distinct(set));
        One("Unorder", (_, set) => set);
        One("VisualTotals", (_, set) => set, 2);
        One("StripCalculatedMembers", (_, set) => set.Pick([.. Enumerable.Range(0, set.Count).Where(i => !Array.Exists(set[i].ToArray(), m => m.Calculated != null))]));
        One("AddCalculatedMembers", (e, set) =>
        {
            if (set.Count == 0 || set.Width != 1)
                return set;
            // Behind the members come those of the query, and among measures all others too (measured).
            var hierarchy = set.Hierarchies[0];
            var made = e.Build();
            made.AddRange(set);
            made.AddRange([.. (hierarchy.IsMeasures ? hierarchy.Members : []).Concat(e.calculated.Where(m => m.Hierarchy == hierarchy && (hierarchy.IsMeasures || set.Members.ToArray().Any(s => s.Depth == m.Depth))))
                .Where(m => !set.Members.Contains(m))]);
            return made.Finish();
        });
        all["MeasureGroupMeasures"] = new(1, 1, (_, _, _) => Vector.Same(Result.Of(TupleSet.Empty)));
        Counted("Head", (set, count) => set.Slice(0, count));
        Counted("Tail", (set, count) => count < 0 ? set.Slice(0, 0) : set.Slice(Math.Max(0, set.Count - count), count));
        all["Subset"] = new(2, 3, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at), e.Values(Need(a, 1), at), a.Length > 2 ? e.Values(Need(a, 2), at) : Vector.Same(Result.Of(ModelValue.Of((long)int.MaxValue)))],
            (_, s) => Result.Of(e.ToCount(s[1]) is var start && start < 0 ? s[0].Set!.Slice(0, 0) : s[0].Set!.Slice(start, e.ToCount(s[2])))));
        all["Hierarchize"] = new(1, 2, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at)], (_, s) => Result.Of(Hierarchize(s[0].Set!, Word(a, 1) == "POST"))));
        all["Extract"] = new(2, int.MaxValue, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at)], (_, s) =>
        {
            var set = s[0].Set!;
            var places = new int[a.Length - 1];
            for (var i = 0; i < places.Length; i++)
            {
                var wanted = ToHierarchy(e.Evaluate(Need(a, i + 1), [e.Start])[0]);
                places[i] = Array.IndexOf(set.Hierarchies, wanted) is >= 0 and var place ? place : throw new MdxException($"The set has no members of {wanted.UniqueName}.");
            }
            var made = e.Build();
            for (var t = 0; t < set.Count; t++)
            {
                var tuple = set[t].ToArray();
                made.Add(Array.ConvertAll(places, p => tuple[p]));
            }
            return Result.Of(Distinct(made.Finish()));
        }));
        all["Descendants"] = new(1, 3, Descendants);
        all["Ascendants"] = new(1, 1, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at)], (i, r) =>
        {
            var made = e.Build();
            for (var member = ToMember(r[0], at[i]); member != null; member = member.Parent)
                made.Add(member);
            return Result.Of(e.Shown(made.Finish()));
        }));

        // ---- By what is in the rows, or by values
        all["Exists"] = new(1, 3, Exists);
        all["NonEmpty"] = new(1, 2, NonEmpty);
        all["Filter"] = new(2, 2, (e, a, at) =>
        {
            var sets = e.Sets(Need(a, 0), at);
            var (values, start) = e.Along(a[0]!, sets, Need(a, 1), at);
            return Each(at, false, [sets], (i, s) =>
            {
                var set = s[0].Set!;
                var kept = new List<int>();
                for (var t = 0; t < set.Count; t++)
                {
                    var value = values[start[i] + t];
                    if (value.Error is { } error)
                        throw error;
                    if (ToTruth(value))
                        kept.Add(t);
                }
                return Result.Of(kept.Count == set.Count ? set : set.Pick([.. kept]));
            });
        });
        all["Order"] = new(2, 3, (e, a, at) =>
        {
            var how = a.Length < 3 ? "ASC" : Word(a, 2) is "ASC" or "DESC" or "BASC" or "BDESC" ? Word(a, 2)! : throw new MdxException("Order knows ASC, DESC, BASC and BDESC.");
            var sets = e.Sets(Need(a, 0), at);
            var fixedSets = Vector.Of([.. Enumerable.Range(0, at.Length).Select(i => sets[i])]);
            return how[0] == 'B' ? e.Sorted(a[0]!, fixedSets, Need(a, 1), at, how == "BDESC") : e.SortedInBranches(a[0]!, fixedSets, Need(a, 1), at, how == "DESC");
        });
        Best("TopCount", true, (_, count, _) => count);
        Best("BottomCount", false, (_, count, _) => count);
        // As many as it takes to reach the sum or the part of it, and one at least; empty values are none of the best but the first of the worst (measured).
        Best("TopSum", true, (values, count, e) => Reaching(values, count, e, true));
        Best("BottomSum", false, (values, count, e) => Reaching(values, count, e, false));
        Best("TopPercent", true, (values, count, e) => Reaching(values, Total(values, e) * count / 100, e, true));
        Best("BottomPercent", false, (values, count, e) => Reaching(values, Total(values, e) * count / 100, e, false));
        all["Generate"] = new(2, 3, Generate);

        // ---- Down and up
        all["DrilldownLevel"] = new(1, 4, (e, a, at) => Drill(e, a, at, null, false));
        all["DrilldownLevelTop"] = new(2, 5, (e, a, at) => DrillBest(e, a, at, true, true));
        all["DrilldownLevelBottom"] = new(2, 5, (e, a, at) => DrillBest(e, a, at, true, false));
        all["DrilldownMember"] = new(2, 5, (e, a, at) => Drill(e, a, at, e.Sets(Need(a, 1), at), false));
        all["DrilldownMemberTop"] = new(3, 5, (e, a, at) => DrillBest(e, a, at, false, true));
        all["DrilldownMemberBottom"] = new(3, 5, (e, a, at) => DrillBest(e, a, at, false, false));
        all["ToggleDrillState"] = new(2, 3, (e, a, at) => Drill(e, a, at, e.Sets(Need(a, 1), at), true));
        all["DrillupLevel"] = new(1, 2, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at), a.Length > 1 ? e.Evaluate(Need(a, 1), at) : Vector.Same(Result.Blank)], (_, s) =>
        {
            var set = s[0].Set!;
            if (set.Count == 0)
                return s[0];
            var tuples = Enumerable.Range(0, set.Count);
            // Without a level the deepest one goes.
            var deepest = s[1].Level is { } level ? level.Depth : Math.Max(0, tuples.Max(t => set[t][0].Depth) - 1);
            return Result.Of(set.Pick([.. tuples.Where(t => set[t][0].Depth <= deepest)]));
        }));
        all["DrillupMember"] = new(2, 2, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at), e.Sets(Need(a, 1), at)], (_, s) => Result.Of(DrilledUp(s[0].Set!, s[1].Set!))));

        // ---- Members by where they stand
        all["Ancestor"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Evaluate(Need(a, 1), at)], (i, r) => Result.Of(e.Above(ToMember(r[0], at[i]), r[1], at[i]))));
        all["Ancestors"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Evaluate(Need(a, 1), at)],
            (i, r) => Result.Of(e.Above(ToMember(r[0], at[i]), r[1], at[i]) is { } above ? e.Shown(TupleSet.Of(above)) : TupleSet.Empty)));
        all["Cousin"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Evaluate(Need(a, 1), at)], (i, r) => Result.Of(Cousin(ToMember(r[0], at[i]), ToMember(r[1], at[i])))));
        all["OpeningPeriod"] = new(0, 2, (e, a, at) => Period(e, a, at, true));
        all["ClosingPeriod"] = new(0, 2, (e, a, at) => Period(e, a, at, false));
        all["ParallelPeriod"] = new(0, 3, (e, a, at) => Each(at, false, [e.Given(a, 0, at), a.Length > 1 && a[1] != null ? e.Values(a[1]!, at) : Vector.Same(Result.Of(ModelValue.Of(1L))), e.Given(a, 2, at)], (i, r) =>
        {
            var member = a.Length > 2 ? ToMember(r[2], at[i]) : e.Current(r[0].Level, at[i]);
            if (member == null || member.Depth == 0)
                return Result.None;
            var above = member.Above(r[0].Level?.Depth ?? member.Depth - 1);
            return Result.Of(Cousin(member, Beside(above, -(long)e.ToCount(r[1]))));
        }));
        all["PeriodsToDate"] = new(0, 2, (e, a, at) => Each(at, false, [e.Given(a, 0, at), e.Given(a, 1, at)], (i, r) =>
        {
            var member = a.Length > 1 ? ToMember(r[1], at[i]) : e.Current(r[0].Level, at[i]);
            if (member == null || member.Depth == 0 || (r[0].Level?.Depth ?? member.Depth - 1) > member.Depth)
                return Result.Of(TupleSet.Empty);
            var all = member.Above(r[0].Level?.Depth ?? member.Depth - 1)!.Below(member.Depth);
            return Result.Of(e.Shown(TupleSet.Of(member.Hierarchy, all[..(all.IndexOf(member) + 1)])));
        }));
        all["LastPeriods"] = new(1, 2, (e, a, at) => Each(at, false, [e.Values(Need(a, 0), at), e.Given(a, 1, at)], (i, r) =>
        {
            if ((a.Length > 1 ? ToMember(r[1], at[i]) : e.Current(null, at[i])) is not { } member)
                return Result.Of(TupleSet.Empty);
            // So many up to the member, with a number below zero from it on.
            var count = e.ToCount(r[0]);
            var level = member.Hierarchy.At(member.Depth);
            var (from, to) = count > 0 ? (Math.Max(0, member.Place - count + 1), member.Place) : (member.Place, Math.Min(level.Length - 1, member.Place - count - 1));
            return Result.Of(count == 0 ? TupleSet.Empty : e.Shown(TupleSet.Of(member.Hierarchy, level.AsSpan(from, to - from + 1))));
        }));

        void One(string name, Func<Evaluator, TupleSet, TupleSet> make, int most = 1) => all[name] = new(1, most, (e, a, at) =>
            Each(at, true, [e.Sets(Need(a, 0), at)], (_, s) => Result.Of(make(e, s[0].Set!))));

        void Counted(string name, Func<TupleSet, int, TupleSet> make) => all[name] = new(1, 2, (e, a, at) =>
            Each(at, true, [e.Sets(Need(a, 0), at), a.Length > 1 ? e.Values(Need(a, 1), at) : Vector.Same(Result.Of(ModelValue.Of(1L)))], (_, s) => Result.Of(make(s[0].Set!, e.ToCount(s[1])))));

        // The first tuples of a set when it is sorted by an expression, the best before the others.
        void Best(string name, bool top, Func<ModelValue[], double, Evaluator, double> count) => all[name] = new(2, 3, (e, a, at) =>
        {
            var node = Need(a, 0);
            var sets = e.Sets(node, at);
            var wanted = e.Values(Need(a, 1), at);
            var withValues = a.Length > 2;
            var (values, start) = withValues ? e.Along(node, sets, Need(a, 2), at) : ([], new int[at.Length + 1]);
            if (!withValues && !name.EndsWith("Count", StringComparison.Ordinal))
                throw new MdxException($"{name} needs an expression.");
            return Each(at, false, [sets, wanted], (i, s) => Result.Of(e.BestOf(s[0].Set!, withValues ? values.AsSpan(start[i], start[i + 1] - start[i]) : default, withValues, s[1], top, count)));
        });
    }

    /// <summary>The best or the worst tuples of a set: sorted by values where there are some, equal ones in the order of the set, and of the worst the other way round.</summary>
    TupleSet BestOf(TupleSet set, ReadOnlySpan<Result> values, bool withValues, in Result wanted, bool top, Func<ModelValue[], double, Evaluator, double> count)
    {
        var number = Calculus.Number(wanted.Value, this.cube);
        if (number < 0)
            throw new MdxException("So many members there cannot be.");
        var keys = new ModelValue[set.Count];
        for (var t = 0; t < values.Length; t++)
            keys[t] = values[t].Error is { } error ? throw error : values[t].Value;
        int[] order = [.. Enumerable.Range(0, set.Count)];
        if (withValues)
            Array.Sort(order, (x, y) => Calculus.Order(keys[y], keys[x], cube) is var by && by != 0 ? by : x.CompareTo(y));
        if (!top)
            Array.Reverse(order);
        var sorted = Array.ConvertAll(order, t => keys[t]);
        var taken = (int)Math.Clamp(Math.Truncate(count(sorted, number, this)), 0, set.Count);
        return set.Pick(order.AsSpan(0, taken));
    }

    static double Total(ModelValue[] values, Evaluator e) => values.Sum(v => Calculus.Number(v, e.cube));

    static double Reaching(ModelValue[] values, double wanted, Evaluator e, bool top)
    {
        var (sum, taken) = (0.0, 0);
        foreach (var value in values)
        {
            if (top && value.IsBlank || taken > 0 && sum >= wanted)
                break;
            sum += Calculus.Number(value, e.cube);
            taken++;
        }
        return taken;
    }

    /// <summary>A set sorted by an expression without regard to who stands below whom.</summary>
    Vector Sorted(Node of, Vector sets, Node expression, Place[] at, bool descending)
    {
        var (values, start) = Along(of, sets, expression, at);
        return Each(at, false, [sets], (i, s) =>
        {
            var set = s[0].Set!;
            for (var t = start[i]; t < start[i + 1]; t++)
            {
                if (values[t].Error is { } error)
                    throw error;
            }
            int[] order = [.. Enumerable.Range(0, set.Count)];
            Array.Sort(order, (x, y) => Calculus.Order(values[start[i] + x].Value, values[start[i] + y].Value, cube) is var by && by != 0 ? descending ? -by : by : x.CompareTo(y));
            return Result.Of(set.Pick(order));
        });
    }

    /// <summary>
    /// A set sorted by an expression within the branches of its hierarchy: members are compared level by level by the values of those above them, each
    /// stands before its descendants, and equal ones keep the order of the hierarchy. Of tuples the first hierarchies keep their order, and the last
    /// one is sorted (all measured).
    /// </summary>
    Vector SortedInBranches(Node of, Vector sets, Node expression, Place[] at, bool descending)
    {
        // The values of all members above those in the sets.
        var asked = new List<Place>();
        var places = new Dictionary<Member[], int>[at.Length];
        var name = NameOf(of);
        for (var i = 0; i < at.Length; i++)
        {
            places[i] = new(TupleComparer.Instance);
            if (sets[i].Set is not { } set || set.Width == 0)
                continue;
            for (var t = 0; t < set.Count; t++)
            {
                for (var member = set[t][^1]; member != null; member = member.Parent)
                {
                    Member[] key = [.. set[t][..^1], member];
                    if (!places[i].TryAdd(key, asked.Count))
                        break;
                    asked.Add(new Place(at[i].Cell.To(key), new Loop(name, set, t, at[i].Loop), at[i].Caller));
                }
            }
        }
        var values = Values(expression, [.. asked]);
        return Each(at, false, [sets], (i, s) =>
        {
            var set = s[0].Set!;
            if (set.Count == 0)
                return s[0];
            var paths = new (Member Member, ModelValue Value)[set.Count][];
            for (var t = 0; t < paths.Length; t++)
            {
                var path = new List<(Member, ModelValue)>();
                for (var member = set[t][^1]; member != null; member = member.Parent)
                {
                    var value = values[places[i][[.. set[t][..^1], member]]];
                    path.Add((member, value.Error is { } error ? throw error : value.Value));
                }
                path.Reverse();
                paths[t] = [.. path];
            }
            int[] order = [.. Enumerable.Range(0, set.Count)];
            Array.Sort(order, (x, y) =>
            {
                for (var h = 0; h < set.Width - 1; h++)
                {
                    if (set[x][h] != set[y][h])
                        return Before(set[x][h], set[y][h]);
                }
                var (a, b) = (paths[x], paths[y]);
                for (var depth = 0; depth < Math.Min(a.Length, b.Length); depth++)
                {
                    var (one, other) = (a[depth], b[depth]);
                    // Two branches with the same key count as one: those of the blanks there are and of the keys no row has.
                    if (one.Member == other.Member || one.Member.IsValue && other.Member.IsValue && one.Member.Code == other.Member.Code && depth + 1 < Math.Max(a.Length, b.Length))
                        continue;
                    var by = Calculus.Order(one.Value, other.Value, cube);
                    return by != 0 ? descending ? -by : by : Before(one.Member, other.Member) is var place && place != 0 ? place : x.CompareTo(y);
                }
                return a.Length != b.Length ? a.Length.CompareTo(b.Length) : Before(a[^1].Member, b[^1].Member) is var last && last != 0 ? last : x.CompareTo(y);
            });
            return Result.Of(set.Pick(order));
        });
    }

    sealed class TupleComparer : IEqualityComparer<Member[]>
    {
        public static readonly TupleComparer Instance = new();
        public bool Equals(Member[]? a, Member[]? b) => TupleSet.Same(a, b);
        public int GetHashCode(Member[] tuple) => tuple.Aggregate(17, (hash, m) => unchecked(hash * 31 + System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(m)));
    }

    /// <summary>Which of two members comes first in their hierarchy; those a query calculates stand behind the others.</summary>
    static int Before(Member a, Member b)
    {
        if (a == b)
            return 0;
        if (a.Hierarchy.IsMeasures)
            return Array.IndexOf(a.Hierarchy.Members, a).CompareTo(Array.IndexOf(a.Hierarchy.Members, b));
        if (a.Calculated != null || b.Calculated != null)
            return a.Calculated != null && b.Calculated != null ? a.Calculated.Index.CompareTo(b.Calculated.Index) : a.Calculated != null ? 1 : -1;
        // The places are known as soon as the members of the hierarchy are.
        _ = a.Hierarchy.Members;
        return a.Start.CompareTo(b.Start);
    }

    /// <summary>A set in the order of its hierarchies: each member before those below it, or with POST behind them.</summary>
    static TupleSet Hierarchize(TupleSet set, bool post)
    {
        int[] order = [.. Enumerable.Range(0, set.Count)];
        Array.Sort(order, (x, y) =>
        {
            for (var h = 0; h < set.Width; h++)
            {
                var (a, b) = (set[x][h], set[y][h]);
                if (a == b)
                    continue;
                if (post && a.Calculated == null && b.Calculated == null && (a.Holds(b) || b.Holds(a)))
                    return a.Holds(b) ? 1 : -1;
                return Before(a, b);
            }
            return x.CompareTo(y);
        });
        return set.Pick(order);
    }

    // ------------------------------------------------------------------------------------------------- below and above

    static Vector Descendants(Evaluator e, Node?[] a, Place[] at)
    {
        var which = Word(a, 2) ?? (a.Length > 2 ? throw new MdxException("Descendants does not know this word.") : null);
        var of = e.Evaluate(Need(a, 0), at);
        var to = a.Length > 1 && a[1] != null && !IsWord(a[1]) ? e.Evaluate(a[1]!, at) : Vector.Same(Result.Blank);
        if (a.Length > 1 && IsWord(a[1]))
            throw new MdxException("Descendants needs a level before the word.");
        return Each(at, true, [of, to], (i, r) =>
        {
            var set = r[0].Set ?? (ToMember(r[0], at[i]) is { } one ? TupleSet.Of(one) : TupleSet.Empty);
            var made = e.Build();
            foreach (var member in set.Members)
            {
                var bottom = member.Hierarchy.Levels.Length - 1;
                // Without a level all that is below, and itself.
                var (depth, how) = a.Length < 2 || a[1] == null ? (which == "LEAVES" ? bottom : member.Depth, which ?? "SELF_AND_AFTER") : (r[1].Level is { } level ? level.Hierarchy == member.Hierarchy ? level.Depth : throw new MdxException("The level is of another hierarchy.")
                    : e.ToCount(e.Values(Vector.Same(r[1]), [at[i]])[0]) is var steps && steps < 0 ? -1 : member.Depth + steps, which ?? "SELF");
                if (depth < 0)
                    continue;
                if (depth > bottom)
                    depth = bottom;
                var (from, last) = how switch
                {
                    "SELF" or "LEAVES" => (depth, depth),
                    "AFTER" => (depth + 1, bottom),
                    "BEFORE" => (member.Depth, depth - 1),
                    "SELF_AND_AFTER" => (depth, bottom),
                    "SELF_AND_BEFORE" => (member.Depth, depth),
                    "SELF_BEFORE_AFTER" => (member.Depth, bottom),
                    "BEFORE_AND_AFTER" => (member.Depth, bottom),
                    _ => throw new MdxException("Descendants does not know this word."),
                };
                if (member.Calculated != null)
                {
                    if (from <= member.Depth && last >= member.Depth)
                        made.Add(member);
                    continue;
                }
                from = Math.Max(from, member.Depth);
                if (from == last)
                    made.AddRange(member.Below(from));
                else if (from < last)
                {
                    var all = member.Hierarchy.Members;
                    for (var m = member.Start; m < member.End; m++)
                    {
                        if (all[m].Depth >= from && all[m].Depth <= last && !(how == "BEFORE_AND_AFTER" && all[m].Depth == depth))
                            made.Add(all[m]);
                    }
                }
            }
            return Result.Of(e.Shown(made.Finish()));
        });
    }

    /// <summary>The member above another on a level, or so many levels above it.</summary>
    Member? Above(Member? member, in Result level, in Place at)
    {
        if (member == null)
            return null;
        if (level.Level is { } wanted)
            return wanted.Hierarchy == member.Hierarchy ? member.Above(wanted.Depth) : throw new MdxException("The level is of another hierarchy.");
        var steps = ToCount(Values(Vector.Same(level), [at])[0]);
        return steps < 0 || steps > member.Depth ? null : member.Above(member.Depth - steps);
    }

    /// <summary>The member that stands below one where another stands below its own ancestor on the same level.</summary>
    static Member? Cousin(Member? member, Member? above)
    {
        if (member == null || above == null || above.Hierarchy != member.Hierarchy || member.Above(above.Depth) is not { } own)
            return null;
        var place = own.Below(member.Depth).IndexOf(member);
        var there = above.Below(member.Depth);
        return place >= 0 && place < there.Length ? there[place] : null;
    }

    /// <summary>An argument that may be left out.</summary>
    Vector Given(Node?[] a, int index, Place[] at) => index < a.Length && a[index] is { } node ? Evaluate(node, at) : Vector.Same(Result.Blank);

    /// <summary>The current member functions of time mean where none is named: that of the level's hierarchy, or of the first one of the table of dates.</summary>
    Member? Current(Level? level, in Place at)
    {
        var hierarchy = level?.Hierarchy ?? Array.Find(cube.Dimensions, d => d.IsTime)?.Default;
        return hierarchy == null ? null : at.Cell.Current(hierarchy);
    }

    /// <summary>The first or the last member below another on a level; without a level on the next one.</summary>
    static Vector Period(Evaluator e, Node?[] a, Place[] at, bool first) => Each(at, false, [e.Given(a, 0, at), e.Given(a, 1, at)], (i, r) =>
    {
        if (a.Length > 0 && a[0] != null && r[0].Level == null)
            throw new MdxException("A level was expected.");
        if ((a.Length > 1 ? ToMember(r[1], at[i]) : e.Current(r[0].Level, at[i])) is not { } member)
            return Result.None;
        var below = member.Below(r[0].Level?.Depth ?? member.Depth + 1);
        return below.Length == 0 ? Result.None : Result.Of(first ? below[0] : below[^1]);
    });

    // ------------------------------------------------------------------------------------------------- what is there

    /// <summary>The tuples of a set that stand in a row with one of another: in the same table, or through the rows of the one that is named.</summary>
    static Vector Exists(Evaluator e, Node?[] a, Place[] at)
    {
        var sets = e.Sets(Need(a, 0), at);
        var others = a.Length > 1 && a[1] != null ? e.Sets(a[1]!, at) : Vector.Same(Result.Of(TupleSet.Empty));
        var group = a.Length > 2 ? e.Values(Need(a, 2), at) : Vector.Same(Result.Blank);
        return Each(at, true, [sets, others, group], (_, s) =>
        {
            var (set, other) = (s[0].Set!, s[1].Set!);
            var withOther = a.Length > 1 && a[1] != null;
            if (withOther && other.Count == 0 || set.Count == 0)
                return Result.Of(set.Slice(0, 0));
            var filter = withOther ? SetFilter.Of(e.cube, other, FilterKind.Members, MostTuples) : null;
            if (s[2].IsBlank)
                return Result.Of(filter == null ? set : new Existence(e.cube, [filter]).Of(set));
            var table = e.cube.Store[s[2].Value.Text] ?? throw Missing($"There is no table {s[2].Value.Text}.", -1);
            // How many of its rows there are for each tuple.
            var counted = e.cube.Measure("__XL_Count " + table.Name)!;
            var from = new Context(e.cube).With(filter);
            var places = new Place[set.Count];
            for (var t = 0; t < places.Length; t++)
                places[t] = new Place(from.Meet(set[t]).Plain(counted), null, null);
            var counts = e.Cells(places);
            return Result.Of(set.Pick([.. Enumerable.Range(0, set.Count).Where(t => counts[t].Error is { } error ? throw error : !counts[t].IsBlank)]));
        });
    }

    /// <summary>The tuples of a set where a value is not empty: that of the measure there is, or one at the tuples of another set.</summary>
    static Vector NonEmpty(Evaluator e, Node?[] a, Place[] at)
    {
        var node = Need(a, 0);
        var sets = e.Sets(node, at);
        if (a.Length == 1)
        {
            var (values, start) = e.Along(node, sets, null, at);
            return Each(at, false, [sets], (i, s) => Pick(s[0].Set!, t => Filled(values[start[i] + t])));
        }
        var others = e.Sets(Need(a, 1), at);
        var places = new List<Place>();
        var begin = new int[at.Length];
        for (var i = 0; i < at.Length; i++)
        {
            begin[i] = places.Count;
            if (sets[i].Set is not { } set || others[i].Set is not { } other)
                continue;
            if (places.Count + (long)set.Count * other.Count > MostTuples)
                throw new MdxException($"The expression goes through more than {MostTuples} members.") { IsLimit = true };
            for (var t = 0; t < set.Count; t++)
            {
                for (var o = 0; o < other.Count; o++)
                    places.Add(at[i].At(at[i].Cell.To(set[t]).Meet(other[o])));
            }
        }
        var cells = e.Cells([.. places]);
        return Each(at, false, [sets, others], (i, s) => Pick(s[0].Set!, t =>
        {
            var (count, any) = (s[1].Set!.Count, false);
            for (var o = 0; o < count; o++)
                any |= Filled(cells[begin[i] + t * count + o]);
            return any;
        }));

        static bool Filled(in Result value) => value.Error is { } error ? throw error : !value.IsBlank;

        static Result Pick(TupleSet set, Func<int, bool> keep) => Result.Of(set.Pick([.. Enumerable.Range(0, set.Count).Where(keep)]));
    }

    /// <summary>Goes through a set and joins the sets, or the texts, an expression gives at each of its tuples.</summary>
    static Vector Generate(Evaluator e, Node?[] a, Place[] at)
    {
        var node = Need(a, 0);
        var sets = e.Sets(node, at);
        var flat = e.Through(node, sets, at);
        var found = e.Evaluate(Need(a, 1), flat.Places);
        var isSet = false;
        for (var p = 0; p < flat.Places.Length && !isSet; p++)
            isSet = found[p].Set != null || found[p].Level != null;
        var all = Word(a, 2) == "ALL";
        if (isSet || all)
        {
            return Each(at, false, [sets], (i, _) =>
            {
                var made = e.Build();
                for (var p = flat.Start[i]; p < flat.Start[i + 1]; p++)
                    made.AddRange(e.ToSet(found[p].Error is { } error ? throw error : found[p], flat.Places[p]));
                var set = e.Shown(made.Finish());
                return Result.Of(all ? set : Distinct(set));
            });
        }
        var values = e.Values(found, flat.Places);
        var between = a.Length > 2 ? e.Values(Need(a, 2), at) : Vector.Same(Result.Of(ModelValue.Of("")));
        return Each(at, false, [sets, between], (i, r) =>
        {
            var texts = new List<string>();
            for (var p = flat.Start[i]; p < flat.Start[i + 1]; p++)
                texts.Add(values[p].Error is { } error ? throw error : Written(e, values[p].Value));
            return texts.Count == 0 ? Result.Blank : Result.Of(ModelValue.Of(string.Join(Written(e, r[1].Value), texts)));
        });
    }

    // ------------------------------------------------------------------------------------------------- drilling

    /// <summary>
    /// Puts behind members those below them: behind all of a level, or behind those of a set. Where they stand there already nothing happens, and
    /// ToggleDrillState then takes them away.
    /// </summary>
    static Vector Drill(Evaluator e, Node?[] a, Place[] at, Vector? members, bool toggle)
    {
        var sets = e.Sets(Need(a, 0), at);
        var recursive = Enumerable.Range(0, a.Length).Any(i => Word(a, i) == "RECURSIVE");
        var made = Enumerable.Range(0, a.Length).Any(i => Word(a, i) == "INCLUDE_CALC_MEMBERS");
        // The third argument is the number of the hierarchy that is meant, or the hierarchy itself.
        var second = members == null && a.Length > 1 && a[1] != null && !IsWord(a[1]) ? e.Evaluate(a[1]!, at) : Vector.Same(Result.Blank);
        var third = a.Length > 2 && a[2] != null && !IsWord(a[2]) ? e.Evaluate(a[2]!, at) : Vector.Same(Result.Blank);
        return Each(at, true, [sets, members ?? Vector.Same(Result.Of(TupleSet.Empty)), second, third], (i, s) =>
        {
            var (set, chosen) = (s[0].Set!, s[1].Set!);
            if (set.Count == 0)
                return s[0];
            var place = s[3].IsBlank ? members != null && chosen.Width == 1 ? Array.IndexOf(set.Hierarchies, chosen.Hierarchies[0]) : 0
                : s[3].Hierarchy is { } hierarchy ? Array.IndexOf(set.Hierarchies, hierarchy) : e.ToCount(s[3]);
            if ((uint)place >= (uint)set.Width)
                return members != null ? s[0] : throw new MdxException("The set has no such hierarchy.");
            // The members are looked for in their own hierarchy, which may be another one than that to drill down in: so pivot tables ask for the
            // items of a field inside those of the one around it.
            var where = members != null && chosen.Width == 1 && Array.IndexOf(set.Hierarchies, chosen.Hierarchies[0]) is >= 0 and var theirs ? theirs : place;
            if (toggle)
            {
                var up = DrilledUp(set, chosen);
                if (up.Count < set.Count)
                    return Result.Of(up);
            }
            var depth = -1;
            if (members == null)
            {
                depth = s[2].Level?.Depth ?? -1;
                for (var t = 0; t < set.Count && s[2].Level == null; t++)
                    depth = Math.Max(depth, set[t][place].Calculated == null ? set[t][place].Depth : -1);
            }
            var lookup = new HashSet<Member>(ReferenceEqualityComparer.Instance);
            for (var c = 0; c < chosen.Count; c++)
                lookup.Add(chosen[c][0]);
            var result = e.Build();
            for (var t = 0; t < set.Count; t++)
            {
                result.Add(set[t]);
                var member = set[t][place];
                if (members == null ? member.Depth == depth && member.Calculated == null : lookup.Contains(set[t][where]))
                {
                    if (t + 1 < set.Count && IsBelow(set[t], set[t + 1], place))
                        continue;
                    AddBelow(set[t].ToArray(), member);
                }
            }
            return Result.Of(e.Shown(result.Finish()));

            void AddBelow(Member[] tuple, Member member)
            {
                Member[] children = [.. member.Children, .. made ? e.calculated.Where(m => m.Parent == member) : []];
                foreach (var child in children)
                {
                    Member[] next = [.. tuple];
                    next[place] = child;
                    result.Add(next);
                    if (recursive && where == place && lookup.Contains(child))
                        AddBelow(next, child);
                }
            }
        });
    }

    /// <summary>Whether a tuple is the same as another but for a member below its member.</summary>
    static bool IsBelow(ReadOnlySpan<Member> above, ReadOnlySpan<Member> below, int place)
    {
        for (var h = 0; h < above.Length; h++)
        {
            if (h == place ? below[h] == above[h] || !above[h].Holds(below[h]) : below[h] != above[h])
                return false;
        }
        return true;
    }

    /// <summary>A set without what stands behind chosen members and below them.</summary>
    static TupleSet DrilledUp(TupleSet set, TupleSet chosen)
    {
        if (set.Count == 0 || chosen.Count == 0)
            return set;
        var place = Math.Max(0, Array.IndexOf(set.Hierarchies, chosen.Hierarchies[0]));
        var lookup = new HashSet<Member>(ReferenceEqualityComparer.Instance);
        for (var c = 0; c < chosen.Count; c++)
            lookup.Add(chosen[c][0]);
        return set.Pick([.. Enumerable.Range(0, set.Count).Where(t =>
        {
            for (var above = set[t][place].Parent; above != null; above = above.Parent)
            {
                if (lookup.Contains(above))
                    return false;
            }
            return true;
        })]);
    }

    /// <summary>Drills down to the best or the worst members below: DrilldownLevelTop(set, count, level, expression), DrilldownMemberTop(set, members, count, expression).</summary>
    static Vector DrillBest(Evaluator e, Node?[] a, Place[] at, bool byLevel, bool top)
    {
        var sets = e.Sets(Need(a, 0), at);
        var count = e.Values(Need(a, byLevel ? 1 : 2), at);
        var members = byLevel ? Vector.Same(Result.Of(TupleSet.Empty)) : e.Sets(Need(a, 1), at);
        var level = byLevel ? e.Given(a, 2, at) : Vector.Same(Result.Blank);
        var expression = a.Length > 3 && !IsWord(a[3]) ? a[3] : null;
        return Each(at, false, [sets, count, members, level], (i, s) =>
        {
            var (set, chosen) = (s[0].Set!, s[2].Set!);
            if (set.Count == 0)
                return s[0];
            var depth = !byLevel ? -1 : s[3].Level?.Depth ?? Enumerable.Range(0, set.Count).Max(t => set[t][0].Depth);
            var result = e.Build();
            for (var t = 0; t < set.Count; t++)
            {
                result.Add(set[t]);
                var member = set[t][0];
                if (!(byLevel ? member.Depth == depth : Enumerable.Range(0, chosen.Count).Any(c => chosen[c][0] == member)) || member.Children.Length == 0)
                    continue;
                if (t + 1 < set.Count && IsBelow(set[t], set[t + 1], 0))
                    continue;
                var below = e.Build();
                foreach (var child in member.Children)
                    below.Add([child, .. set[t][1..]]);
                var children = e.Shown(below.Finish());
                var values = expression == null ? [] : e.Along(a[0]!, Vector.Same(Result.Of(children)), expression, [at[i]]).Values;
                result.AddRange(e.BestOf(children, values, expression != null, s[1], top, (_, number, _) => number));
            }
            return Result.Of(result.Finish());
        });
    }
}
