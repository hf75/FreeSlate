using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

// The functions that give values: over sets, of texts and numbers. Those Excel's engine does not have give an error here as well (measured one by one,
// tests/corpus/xlsx/questions/cube/01): UCase, Format, Year, IsNumeric, Predict ...
sealed partial class Evaluator
{
    /// <param name="Least">The fewest arguments it takes.</param>
    /// <param name="Most">The most.</param>
    sealed record Function(int Least, int Most, Func<Evaluator, Node?[], Place[], Vector> Run);

    static readonly Dictionary<string, Function> Functions = All();

    static Dictionary<string, Function> All()
    {
        var all = new Dictionary<string, Function>(StringComparer.OrdinalIgnoreCase);
        AddChoices(all);
        AddStatistics(all);
        AddTexts(all);
        AddMembers(all);
        AddSets(all);
        return all;
    }

    Vector Call(CallNode node, Place[] at)
    {
        if (!Functions.TryGetValue(node.Name, out var function))
            throw Missing($"There is no function {node.Name}.", node.Position);
        return function.Run(this, node.Arguments, at);
    }

    static Node Need(Node?[] arguments, int index) => index < arguments.Length && arguments[index] is { } node ? node : throw new MdxException("An argument is missing.");

    // ------------------------------------------------------------------------------------------------- choices and questions

    static void AddChoices(Dictionary<string, Function> all)
    {
        all["Iif"] = new(3, 3, (e, a, at) =>
        {
            var condition = e.Values(Need(a, 0), at);
            var (choice, errors) = (new int[at.Length], new Result[at.Length]);
            var truth = Each(at, true, [condition], (_, c) => Result.Of(ModelValue.Of(ToTruth(c[0]))));
            if (truth.IsFixed)
                return truth[0].Error != null ? truth : e.Evaluate(Need(a, truth[0].Value.Logical ? 1 : 2), at);
            for (var i = 0; i < at.Length; i++)
            {
                errors[i] = truth[i];
                choice[i] = truth[i].Error != null ? -1 : truth[i].Value.Logical ? 0 : 1;
            }
            return e.Choose([a[1], a[2]], choice, errors, at);
        });
        all["CoalesceEmpty"] = new(1, int.MaxValue, (e, a, at) =>
        {
            var results = new Result[at.Length];
            int[] open = [.. Enumerable.Range(0, at.Length)];
            for (var n = 0; n < a.Length && open.Length > 0; n++)
            {
                var values = e.Values(Need(a, n), Array.ConvertAll(open, i => at[i]));
                var left = new List<int>();
                for (var i = 0; i < open.Length; i++)
                {
                    if (values[i].IsBlank)
                        left.Add(open[i]);
                    else
                        results[open[i]] = values[i];
                }
                open = [.. left];
            }
            return Vector.Of(results);
        });
        // What fails is not empty (measured).
        all["IsEmpty"] = new(1, 1, (e, a, at) => Judge(e.Values(Need(a, 0), at), at, r => r.IsBlank));
        all["IsError"] = new(1, 1, (e, a, at) => Judge(e.Values(Need(a, 0), at), at, r => r.Error != null));
        all["IsLeaf"] = new(1, 1, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at)], (i, r) => Truth(ToMember(r[0], at[i]) is { } member && member.Children.Length == 0)));
        all["IsAncestor"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Evaluate(Need(a, 1), at)],
            (i, r) => Truth(ToMember(r[0], at[i]) is { } above && ToMember(r[1], at[i]) is { } below && above != below && above.Holds(below))));
        all["IsSibling"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Evaluate(Need(a, 1), at)],
            (i, r) => Truth(ToMember(r[0], at[i]) is { } one && ToMember(r[1], at[i]) is { } other && one.Hierarchy == other.Hierarchy && one.Parent == other.Parent && one.Depth == other.Depth)));
        // Leaves are generation 0.
        all["IsGeneration"] = new(2, 2, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at), e.Values(Need(a, 1), at)],
            (i, r) => Truth(ToMember(r[0], at[i]) is { Hierarchy.IsMeasures: false } member && member.Hierarchy.Levels.Length - 1 - member.Depth == e.ToCount(r[1]))));
        all["DIVIDE"] = new(2, 3, (e, a, at) => Each(at, true, [e.Values(Need(a, 0), at), e.Values(Need(a, 1), at), a.Length > 2 ? e.Values(Need(a, 2), at) : Vector.Same(Result.Blank)],
            (_, r) => Calculus.Number(r[1].Value, e.cube) == 0 ? r[2] : Result.Of(Calculus.Of(Operator.Divide, r[0].Value, r[1].Value, e.cube))));

        static Result Truth(bool truth) => Result.Of(ModelValue.Of(truth));

        static Vector Judge(Vector values, Place[] at, Func<Result, bool> question)
        {
            if (values.IsFixed)
                return Vector.Same(Truth(question(values[0])));
            var results = new Result[at.Length];
            for (var i = 0; i < results.Length; i++)
                results[i] = Truth(question(values[i]));
            return Vector.Of(results);
        }
    }

    // ------------------------------------------------------------------------------------------------- numbers of sets

    static void AddStatistics(Dictionary<string, Function> all)
    {
        all["Count"] = new(1, 2, (e, a, at) =>
        {
            var node = Need(a, 0);
            var sets = e.Evaluate(node, at);
            if (a.Length > 1 && Word(a, 1) is not ("EXCLUDEEMPTY" or "INCLUDEEMPTY"))
                throw new MdxException("Count knows EXCLUDEEMPTY and INCLUDEEMPTY.");
            if (a.Length < 2 || Word(a, 1) == "INCLUDEEMPTY")
            {
                // A tuple by itself counts its members, and {(…)} is one (measured); nothing is left of one no row has.
                return Each(at, true, [sets], (i, r) => Result.Of(ModelValue.Of((long)(r[0].IsLevels ? r[0].Levels!.Length
                    : e.ToSet(r[0], at[i]) is var set && r[0].Tuple is { Length: > 1 } tuple && set.Count == 1 ? tuple.Length : set.Count))));
            }
            sets = e.Sets(sets, at);
            var (values, start) = e.Along(node, sets, null, at);
            return Each(at, false, [sets], (i, _) =>
            {
                var count = 0L;
                for (var v = start[i]; v < start[i + 1]; v++)
                    count += values[v].Error is { } error ? throw error : values[v].IsBlank ? 0 : 1;
                return Result.Of(ModelValue.Of(count));
            });
        });
        // In the formula of a measure every member is empty, and there are none to count (measured).
        all["DistinctCount"] = new(1, 1, (e, a, at) =>
        {
            var sets = e.Sets(Need(a, 0), at);
            var (places, start) = e.Through(a[0]!, sets, at);
            var values = new Result[places.Length];
            int[] others = [.. Enumerable.Range(0, places.Length).Where(p => places[p].Caller is not { } caller || Definition(places[p].Cell) != caller.Definition)];
            var found = e.Cells(Array.ConvertAll(others, p => places[p]));
            for (var p = 0; p < others.Length; p++)
                values[others[p]] = found[p];
            return Each(at, false, [sets], (i, r) =>
            {
                var (count, lookup) = (0L, new TupleLookup(r[0].Set!));
                for (var v = start[i]; v < start[i + 1]; v++)
                    count += values[v].Error == null && !values[v].IsBlank && lookup.Find(r[0].Set![v - start[i]]) == v - start[i] ? 1 : 0;
                return Result.Of(ModelValue.Of(count));
            });
        });
        Over("Sum", (e, values) =>
        {
            // Texts have no sum; there is one letter less than an error (measured: "").
            var sum = ModelValue.Blank;
            foreach (var value in values)
            {
                if (value.Kind == ModelValue.TextKind)
                    return ModelValue.Of("");
                sum = Calculus.Of(Operator.Add, sum, value, e.cube);
            }
            return sum;
        });
        Over("Min", (e, values) => Extreme(values, e, -1), true);
        Over("Max", (e, values) => Extreme(values, e, 1), true);
        Numbers("Avg", values => values.Length == 0 ? null : Mean(values));
        Numbers("Median", values =>
        {
            Array.Sort(values);
            return values.Length == 0 ? null : values.Length % 2 == 1 ? values[values.Length / 2] : (values[values.Length / 2 - 1] + values[values.Length / 2]) / 2;
        });
        foreach (var name in new[] { "Stdev", "Stddev" })
        {
            Numbers(name, values => values.Length < 2 ? null : Math.Sqrt(Squares(values) / (values.Length - 1)));
            Numbers(name + "P", values => values.Length == 0 ? null : Math.Sqrt(Squares(values) / values.Length));
        }
        foreach (var name in new[] { "Var", "Variance" })
        {
            Numbers(name, values => values.Length < 2 ? null : Squares(values) / (values.Length - 1));
            Numbers(name + "P", values => values.Length == 0 ? null : Squares(values) / values.Length);
        }
        Pairs("Covariance", 1, (_, p) => p.Count == 0 ? null : p.Product / p.Count);
        Pairs("CovarianceN", 1, (_, p) => p.Count < 2 ? null : p.Product / (p.Count - 1));
        Pairs("Correlation", 1, (_, p) => p.Count < 2 ? null : p.Product / Math.Sqrt(p.SquaresX * p.SquaresY));
        Pairs("LinRegSlope", 1, (_, p) => p.Count < 2 ? null : p.Slope);
        Pairs("LinRegIntercept", 1, (_, p) => p.Count < 2 ? null : p.Intercept);
        Pairs("LinRegR2", 1, (_, p) => p.Count < 2 ? null : p.Product * p.Product / (p.SquaresX * p.SquaresY));
        // What the line leaves over, for each point beyond the two that make a line (measured).
        Pairs("LinRegVariance", 1, (_, p) => p.Count < 3 ? null : (p.SquaresY - p.Slope * p.Product) / (p.Count - 2));
        Pairs("LinRegPoint", 0, (x, p) => p.Count < 2 ? null : p.Intercept + p.Slope * x);
        all["Rank"] = new(2, 3, Rank);
        all["Aggregate"] = new(1, 2, Aggregate);

        // A function of the values an expression has at the members of a set; empty ones do not count.
        void Over(string name, Func<Evaluator, List<ModelValue>, ModelValue> make, bool needed = false) => all[name] = new(needed ? 2 : 1, 2, (e, a, at) =>
        {
            var sets = e.Sets(Need(a, 0), at);
            var (values, start) = e.Along(a[0]!, sets, a.Length > 1 ? Need(a, 1) : null, at);
            return Each(at, false, [sets], (i, _) =>
            {
                var filled = new List<ModelValue>();
                for (var v = start[i]; v < start[i + 1]; v++)
                {
                    if (values[v].Error is { } error)
                        throw error;
                    if (!values[v].IsBlank)
                        filled.Add(values[v].Value);
                }
                return Result.Of(make(e, filled));
            });
        });

        void Numbers(string name, Func<double[], double?> make) => Over(name, (e, values) => make([.. values.Select(v => Calculus.Number(v, e.cube))]) is { } number ? ModelValue.Of(number) : default);

        void Pairs(string name, int from, Func<double, Line, double?> make) => all[name] = new(from == 0 ? 4 : 2, from == 0 ? 4 : 3, (e, a, at) =>
        {
            var x = from == 0 ? e.Values(Need(a, 0), at) : Vector.Same(Result.Blank);
            var node = Need(a, 1 - from);
            var sets = e.Sets(node, at);
            var (ys, start) = e.Along(node, sets, Need(a, 2 - from), at);
            // Without a second expression the points stand one behind the other.
            var xs = a.Length > 3 - from ? e.Along(node, sets, Need(a, 3 - from), at).Values : null;
            return Each(at, false, [sets, x], (i, r) =>
            {
                var points = new List<(double X, double Y)>();
                for (var v = start[i]; v < start[i + 1]; v++)
                {
                    if ((ys[v].Error ?? xs?[v].Error) is { } error)
                        throw error;
                    if (!ys[v].IsBlank && (xs == null || !xs[v].IsBlank))
                        points.Add((xs == null ? v - start[i] + 1 : Calculus.Number(xs[v].Value, e.cube), Calculus.Number(ys[v].Value, e.cube)));
                }
                return Result.Of(make(Calculus.Number(r[1].Value, e.cube), Line.Of(points)) is { } number ? ModelValue.Of(number) : default);
            });
        });
    }

    static ModelValue Extreme(List<ModelValue> values, Evaluator e, int direction)
    {
        var found = ModelValue.Blank;
        foreach (var value in values)
        {
            if (found.IsBlank || e.cube.Store.Collation.Compare(value, found) * direction > 0)
                found = value;
        }
        return found;
    }

    static double Mean(ReadOnlySpan<double> values)
    {
        var sum = 0.0;
        foreach (var value in values)
            sum += value;
        return sum / values.Length;
    }

    /// <summary>The sum of the squares of the differences to the mean.</summary>
    static double Squares(ReadOnlySpan<double> values)
    {
        var (mean, sum) = (Mean(values), 0.0);
        foreach (var value in values)
            sum += (value - mean) * (value - mean);
        return sum;
    }

    /// <summary>The straight line nearest to some points, and what it is made of: sums of products of the differences to the means.</summary>
    readonly record struct Line(int Count, double MeanX, double MeanY, double SquaresX, double SquaresY, double Product)
    {
        public double Slope => Product / SquaresX;
        public double Intercept => MeanY - Slope * MeanX;

        public static Line Of(List<(double X, double Y)> points)
        {
            if (points.Count == 0)
                return default;
            var (x, y) = (points.Average(p => p.X), points.Average(p => p.Y));
            var (xx, yy, xy) = (0.0, 0.0, 0.0);
            foreach (var point in points)
            {
                xx += (point.X - x) * (point.X - x);
                yy += (point.Y - y) * (point.Y - y);
                xy += (point.X - x) * (point.Y - y);
            }
            return new(points.Count, x, y, xx, yy, xy);
        }
    }

    /// <summary>
    /// The place of a member or tuple in a set, from 1, and 0 where the set does not have it; with an expression one more than there are members with a
    /// greater value (measured: two alike have the same rank).
    /// </summary>
    static Vector Rank(Evaluator e, Node?[] a, Place[] at)
    {
        var tuples = e.Evaluate(Need(a, 0), at);
        var sets = e.Sets(Need(a, 1), at);
        if (a.Length < 3)
        {
            var lookups = new Dictionary<TupleSet, TupleLookup>(ReferenceEqualityComparer.Instance);
            return Each(at, true, [tuples, sets], (i, r) =>
            {
                if (ToTuple(r[0], at[i]) is not { } tuple)
                    return Result.Of(ModelValue.Of(0L));
                var set = r[1].Set!;
                if (!lookups.TryGetValue(set, out var lookup))
                    lookups[set] = lookup = new TupleLookup(set);
                return Result.Of(ModelValue.Of(lookup.Find(tuple) + 1L));
            });
        }
        var expression = Need(a, 2);
        var (values, start) = e.Along(a[1]!, sets, expression, at);
        // The value at the member itself.
        var own = new Place[at.Length];
        for (var i = 0; i < own.Length; i++)
        {
            own[i] = at[i];
            if (tuples[i].Error == null && ToTuple(tuples[i], at[i]) is { } tuple)
                own[i] = at[i].At(at[i].Cell.To(tuple));
        }
        var values1 = e.Values(expression, own);
        return Each(at, false, [tuples, sets, values1], (i, r) =>
        {
            if (ToTuple(r[0], at[i]) is not { } tuple || new TupleLookup(r[1].Set!).Find(tuple) < 0)
                return Result.Of(ModelValue.Of(0L));
            var rank = 1L;
            for (var v = start[i]; v < start[i + 1]; v++)
            {
                if (values[v].Error is { } error)
                    throw error;
                if (Calculus.Order(values[v].Value, r[2].Value, e.cube) > 0)
                    rank++;
            }
            return Result.Of(ModelValue.Of(rank));
        });
    }

    /// <summary>
    /// The value a measure has for all members of a set together. Excel's engine has it only without an expression, and only in members of hierarchies
    /// (measured): in the formula of a measure there is no other measure it could be of.
    /// </summary>
    static Vector Aggregate(Evaluator e, Node?[] a, Place[] at)
    {
        if (a.Length > 1)
            throw new MdxException("Aggregate takes a set and nothing else.");
        var sets = e.Sets(Need(a, 0), at);
        var filters = new Dictionary<TupleSet, SetFilter?>(ReferenceEqualityComparer.Instance);
        var asked = new Place[at.Length];
        var results = new Result[at.Length];
        for (var i = 0; i < at.Length; i++)
        {
            asked[i] = at[i];
            if (sets[i].Error != null)
            {
                results[i] = sets[i];
                continue;
            }
            try
            {
                if (at[i].Caller is not { Definition.Hierarchy.IsMeasures: false } caller)
                    throw new MdxException("Aggregate can only be in the formula of a member of a hierarchy.");
                var set = sets[i].Set!;
                // The member itself stands for nothing in its own set: Aggregate([Products].[Color].CurrentMember) in WHERE is empty (measured).
                if (Array.IndexOf(set.Hierarchies, caller.Definition.Hierarchy) is >= 0 and var own && set.Count > 0)
                {
                    int[] others = [.. Enumerable.Range(0, set.Count).Where(t => set[t][own] != caller.Definition)];
                    if (others.Length < set.Count)
                        set = set.Pick(others);
                }
                if (!filters.TryGetValue(set, out var filter))
                    filters[set] = filter = SetFilter.Of(e.cube, set, FilterKind.Members, MostTuples);
                // The set stands in the place of what was said about its hierarchies.
                Member[] free = [.. set.Hierarchies.Where(h => !h.IsMeasures).Select(h => h.All)];
                asked[i] = at[i].At(at[i].Cell.Without(caller.Definition).To(free).With(filter));
            }
            catch (MdxException error) when (!error.IsLimit)
            {
                results[i] = Result.Of(error);
            }
        }
        int[] open = [.. Enumerable.Range(0, at.Length).Where(i => results[i].Error == null)];
        var cells = e.Cells(Array.ConvertAll(open, i => asked[i]));
        for (var i = 0; i < open.Length; i++)
            results[open[i]] = cells[i];
        return Vector.Of(results);
    }

    // ------------------------------------------------------------------------------------------------- texts and numbers

    static void AddTexts(Dictionary<string, Function> all)
    {
        One("Abs", (e, v) => v.Kind switch
        {
            ModelValue.WholeKind when v.Whole != long.MinValue => ModelValue.Of(Math.Abs(v.Whole)),
            ModelValue.MoneyKind when v.Whole != long.MinValue => ModelValue.OfMoney(Math.Abs(v.Whole)),
            _ => ModelValue.Of(Math.Abs(Calculus.Number(v, e.cube))),
        });
        One("Int", (e, v) => ModelValue.Of(Math.Floor(Calculus.Number(v, e.cube))));
        One("Len", (e, v) => ModelValue.Of((long)Written(e, v).Length));
        One("LCase", (e, v) => ModelValue.Of(Written(e, v).ToLowerInvariant()));
        One("Trim", (e, v) => ModelValue.Of(Written(e, v).Trim(' ')));
        One("CInt", (e, v) => Whole(e, v));
        One("CLng", (e, v) => Whole(e, v));
        One("CDbl", (e, v) => ModelValue.Of(Calculus.Number(v, e.cube)));
        One("CStr", (e, v) => ModelValue.Of(Written(e, v)));
        One("CDate", (e, v) => v.Kind == ModelValue.TextKind ? DaxDates.TryRead(v.Text, e.cube.Culture, e.options.Now ?? DateTime.Now, out var days) ? ModelValue.OfDate(days)
            : throw new MdxException($"The text \"{v.Text}\" is no date.") : ModelValue.OfDate(Calculus.Number(v, e.cube)));
        One("Month", (e, v) => ModelValue.Of((long)DaxDates.Parts(Days(e, v)).Date.Month));
        Some("Weekday", 1, 2, (e, v) =>
        {
            // The days are counted from Sunday, or from the one that is named: 2 for Monday.
            var first = v.Length > 1 && !v[1].IsBlank ? (int)Calculus.Number(v[1].Value, e.cube) : 1;
            return ModelValue.Of((double)(((int)DaxDates.Parts(Days(e, v[0].Value)).Date.DayOfWeek - (first - 1) + 7) % 7 + 1));
        });
        Some("Left", 2, 2, (e, v) => Written(e, v[0].Value) is var text ? ModelValue.Of(text[..Math.Min(text.Length, Length(e, v[1]))]) : default);
        Some("Right", 2, 2, (e, v) => Written(e, v[0].Value) is var text ? ModelValue.Of(text[^Math.Min(text.Length, Length(e, v[1]))..]) : default);
        Some("Mid", 2, 3, (e, v) =>
        {
            var (text, start) = (Written(e, v[0].Value), e.ToCount(v[1]));
            if (start < 1)
                throw new MdxException("Mid counts letters from 1.");
            var rest = start > text.Length ? "" : text[(start - 1)..];
            return ModelValue.Of(v.Length > 2 ? rest[..Math.Min(rest.Length, Length(e, v[2]))] : rest);
        });
        Some("InStr", 2, 4, (e, v) =>
        {
            // The place to begin at may be left out: InStr("abc","b"). The case never counts (measured).
            var named = v.Length > 2 && v[0].Value.Kind != ModelValue.TextKind;
            var (start, text, wanted) = (named ? e.ToCount(v[0]) : 1, Written(e, v[named ? 1 : 0].Value), Written(e, v[named ? 2 : 1].Value));
            if (start < 1)
                throw new MdxException("InStr counts letters from 1.");
            return ModelValue.Of(start > text.Length + 1 ? 0L : text.IndexOf(wanted, start - 1, StringComparison.OrdinalIgnoreCase) + 1L);
        });
        Some("Round", 1, 2, (e, v) =>
        {
            if (v[0].IsBlank)
                return default;
            var digits = v.Length > 1 ? e.ToCount(v[1]) : 0;
            if (digits is < 0 or > 22)
                throw new MdxException("Round takes 0 to 22 digits.");
            // Moved to the left first, and halves to the even digit: 2.55 gives 2.6, 1.005 with two digits 1 (measured).
            var (number, power) = (Calculus.Number(v[0].Value, e.cube), Math.Pow(10, digits));
            var moved = number * power;
            return ModelValue.Of(double.IsFinite(moved) ? Math.Round(moved, MidpointRounding.ToEven) / power : number);
        });
        all["Now"] = new(0, 0, (e, _, _) => Vector.Same(Result.Of(ModelValue.OfDate(DaxDates.Number(e.options.Now ?? DateTime.Now)))));
        all["Pi"] = new(0, 0, (_, _, _) => Vector.Same(Result.Of(ModelValue.Of(Math.PI))));
        all["UserName"] = new(0, 0, (e, _, _) => Vector.Same(Result.Of(ModelValue.Of(e.options.UserName ?? ""))));
        all["CustomData"] = new(0, 0, (e, _, _) => Vector.Same(Result.Of(e.options.CustomData is { } data ? ModelValue.Of(data) : default)));

        void One(string name, Func<Evaluator, ModelValue, ModelValue> make) => all[name] = new(1, 1, (e, a, at) =>
            Each(at, true, [e.Values(Need(a, 0), at)], (_, v) => v[0].IsBlank ? v[0] : Result.Of(make(e, v[0].Value))));

        void Some(string name, int least, int most, Func<Evaluator, Result[], ModelValue> make) => all[name] = new(least, most, (e, a, at) =>
            Each(at, true, [.. a.Select((_, i) => e.Values(Need(a, i), at))], (_, v) => Result.Of(make(e, v))));

        static int Length(Evaluator e, in Result value) => Math.Max(0, e.ToCount(value));

        static double Days(Evaluator e, in ModelValue value) => value.Kind == ModelValue.TextKind && DaxDates.TryRead(value.Text, e.cube.Culture, e.options.Now ?? DateTime.Now, out var days) ? days : Calculus.Number(value, e.cube);

        static ModelValue Whole(Evaluator e, in ModelValue value)
        {
            var number = Math.Round(Calculus.Number(value, e.cube), MidpointRounding.ToEven);
            return Math.Abs(number) < 9e18 ? ModelValue.Of((long)number) : throw new MdxException("The number is too large for a whole one.");
        }
    }

    /// <summary>A value as CStr writes it: in the language of the model, TRUE as -1.</summary>
    static string Written(Evaluator e, in ModelValue value) => value.Kind == ModelValue.LogicalKind ? value.Logical ? "-1" : "0" : Conversion.Text(value, e.cube.Culture);

    // ------------------------------------------------------------------------------------------------- members

    static void AddMembers(Dictionary<string, Function> all)
    {
        Text("StrToValue", 1, (e, text, at) => e.Values(e.Read(text), at));
        Text("StrToMember", 2, (e, text, at) => Each(at, true, [e.Evaluate(e.Read(text), at)], (i, r) => Result.Of(ToMember(r[0], at[i]))));
        Text("StrToTuple", 2, (e, text, at) => Each(at, true, [e.Evaluate(e.Read(text), at)], (i, r) => ToTuple(r[0], at[i]) is { } tuple ? Result.Of(tuple) : Result.None));
        Text("StrToSet", 2, (e, text, at) => e.Sets(e.Read(text), at));
        Text("NameToSet", 1, (e, text, at) => e.Sets(e.Read(text), at));
        all["LookupCube"] = new(2, 2, (e, a, at) => Each(at, false, [e.Values(Need(a, 0), at), e.Values(Need(a, 1), at)], (_, r) =>
        {
            if (!Cube.Same(r[0].Value.Text.Trim('[', ']'), Cube.Name))
                throw new MdxException($"There is no cube {r[0].Value.Text}.");
            return e.Values(e.Read(r[1].Value.Text), [e.Start])[0];
        }));
        all["MemberToStr"] = new(1, 1, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at)], (i, r) => ToMember(r[0], at[i]) is { } member ? Result.Of(ModelValue.Of(member.UniqueName)) : Result.Blank));
        all["TupleToStr"] = new(1, 1, (e, a, at) => Each(at, true, [e.Evaluate(Need(a, 0), at)], (i, r) => ToTuple(r[0], at[i]) is { } tuple ? Result.Of(ModelValue.Of($"({string.Join(',', tuple.Select(m => m.UniqueName))})")) : Result.Blank));
        all["SetToStr"] = new(1, 1, (e, a, at) => Each(at, true, [e.Sets(Need(a, 0), at)], (_, r) =>
        {
            var set = r[0].Set!;
            var names = new string[set.Count];
            for (var i = 0; i < names.Length; i++)
                names[i] = UniqueNameOf(set[i]);
            return Result.Of(ModelValue.Of("{" + string.Join(',', names) + "}"));
        }));
        // Whether a measure may be asked for here: of a model all may.
        all["ValidMeasure"] = new(1, 1, (e, a, at) => e.Evaluate(Need(a, 0), at));
        all["Root"] = new(0, 1, (_, _, _) => Vector.Same(Result.None));
        all["Axis"] = new(1, 1, (e, a, at) => Each(at, true, [e.Values(Need(a, 0), at)], (_, r) =>
            e.ToCount(r[0]) is >= 0 and var number && number < e.axes.Length && e.axes[number] is { } axis ? Result.Of(axis) : throw new MdxException("There is no such axis yet.")));
        Kpi("KPIValue", KpiPart.Value);
        Kpi("KPIGoal", KpiPart.Goal);
        Kpi("KPIStatus", KpiPart.Status);
        Kpi("KPITrend", KpiPart.Trend);

        void Text(string name, int most, Func<Evaluator, string, Place[], Vector> make) => all[name] = new(1, most, (e, a, at) =>
        {
            if (a.Length > 1 && Word(a, 1) != "CONSTRAINED")
                throw new MdxException($"{name} knows CONSTRAINED and nothing else.");
            var texts = e.Values(Need(a, 0), at);
            if (texts.IsFixed)
                return texts[0].Error != null ? texts : make(e, Given(texts[0]), at);
            var results = new Result[at.Length];
            foreach (var group in Enumerable.Range(0, at.Length).GroupBy(i => texts[i].Error != null ? null : texts[i].Value.Text, StringComparer.Ordinal))
            {
                int[] some = [.. group];
                var made = group.Key == null ? default : make(e, Given(texts[some[0]]), Array.ConvertAll(some, i => at[i]));
                for (var i = 0; i < some.Length; i++)
                    results[some[i]] = group.Key == null ? texts[some[i]] : made[i];
            }
            return Vector.Of(results);

            string Given(in Result result)
            {
                var text = result.Value.Kind == ModelValue.TextKind ? result.Value.Text : throw new MdxException("A text with an expression was expected.");
                return a.Length < 2 || e.IsNamed(e.Read(text)) ? text : throw new MdxException("With CONSTRAINED the text can only name members.");
            }
        });

        void Kpi(string name, KpiPart part) => all[name] = new(1, 1, (e, a, at) => Each(at, true, [e.Values(Need(a, 0), at)], (_, r) =>
        {
            if (r[0].Value.Kind != ModelValue.TextKind || e.cube.Store.Model.Measure(r[0].Value.Text)?.Kpi == null)
                throw Missing($"The model has no key figure {r[0].Value}.", -1);
            return Result.Of(e.cube.Kpi(r[0].Value.Text, part));
        }));
    }

    /// <summary>Whether an expression names members, tuples and sets of them and has no function in it.</summary>
    bool IsNamed(Node node) => node switch
    {
        PathNode path => Bind(path).Used == path.Segments.Length,
        TupleNode tuple => Array.TrueForAll(tuple.Items, IsNamed),
        SetNode set => Array.TrueForAll(set.Items, IsNamed),
        _ => false,
    };

    readonly Dictionary<string, Node> read = new(StringComparer.Ordinal);

    /// <summary>An expression that stands in a text.</summary>
    Node Read(string text)
    {
        if (!read.TryGetValue(text, out var node))
        {
            node = Parser.Expression(text);
            Collect(node);
            Check(node);
            read[text] = node;
        }
        return node;
    }

    /// <summary>The sets of the axes of the query, as soon as they are known.</summary>
    TupleSet?[] axes = [];
}
