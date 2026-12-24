namespace FreeSlate.Mashup;

/// <summary>The functions of lists.</summary>
static class ListLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Choices("Occurrence", ("First", 0), ("Last", 1), ("All", 2), ("Optional", 0), ("Required", 1), ("Repeating", 2));
        to.Choices("Order", "Ascending", "Descending");
        to.Choices("PercentileMode", ("ExcelInc", 1), ("ExcelExc", 2), ("SqlDisc", 3), ("SqlCont", 4));
        Counts(to);
        Parts(to);
        Searches(to);
        Changes(to);
        Sets(to);
        Orders(to);
        Sums(to);
        Rules(to);
    }

    // --- How many, which ------------------------------------------------------------------------------------------

    static void Counts(LibraryBuilder to)
    {
        to.Function("List.Count", "(list as list) as number", c => MNumber.Of(c.List(0).Count));
        to.Function("List.NonNullCount", "(list as list) as number", c => MNumber.Of(c.List(0).Values.LongCount(v => !v.IsNull)));
        to.Function("List.IsEmpty", "(list as list) as logical", c => MLogical.Of(!c.List(0).Items.Any()));
        to.Function("List.IsDistinct", "(list as list, optional equationCriteria as any) as logical", c =>
        {
            var equation = Equation.OfSets(c[1]);
            var seen = new HashSet<MValue>(equation.Equality);
            return MLogical.Of(c.List(0).Values.All(v => seen.Add(equation.Key(v))));
        });
        to.Function("List.MatchesAll", "(list as list, condition as function) as logical", c =>
        {
            var condition = c.Callback(1);
            // It asks for one that does not meet the condition, which an answer that is neither yes nor no shows (measured).
            return MLogical.Of(!c.List(0).Values.Any(v => condition.Invoke(v) switch
            {
                MLogical logical => !logical.IsTrue,
                MNull => true,
                var other => throw MException.Expression("The condition is neither true nor false.", new MRecord(("Operator", MText.Of("not")), ("Value", other))),
            }));
        });
        to.Function("List.MatchesAny", "(list as list, condition as function) as logical", c =>
        {
            var condition = c.Callback(1);
            return MLogical.Of(c.List(0).Values.Any(v => Holds(condition, v)));
        });
        to.Function("List.AllTrue", "(list as list) as logical", c => MLogical.Of(c.List(0).Values.All(v => v.IsNull || IsTrue(v))));
        to.Function("List.AnyTrue", "(list as list) as logical", c => MLogical.Of(c.List(0).Values.Any(IsTrue)));
    }

    /// <summary>What a condition says of a value; nothing (null) is no.</summary>
    internal static bool Holds(MFunction condition, MValue value) => IsTrue(condition.Invoke(value));

    static bool IsTrue(MValue value) => value switch
    {
        MLogical logical => logical.IsTrue,
        MNull => false,
        _ => throw MException.NotOfType(value, MType.Logical),
    };

    // --- Parts ----------------------------------------------------------------------------------------------------

    static void Parts(LibraryBuilder to)
    {
        to.Function("List.First", "(list as list, optional defaultValue as any) as any", c => c.List(0).Items.FirstOrDefault() is { } first ? first.Value : c[1]);
        to.Function("List.Last", "(list as list, optional defaultValue as any) as any", c =>
        {
            var list = c.List(0);
            var last = list.TryCount(out var count) && count is > 0 and <= int.MaxValue ? list.At((int)count - 1) : list.Items.LastOrDefault();
            return last != null ? last.Value : c[1];
        });
        to.Function("List.Single", "(list as list) as any", c => Only(c.List(0)) ?? throw MException.Expression("The list has no item.", c[0]));
        to.Function("List.SingleOrDefault", "(list as list, optional default as any) as any", c => Only(c.List(0)) ?? c[1]);

        to.Function("List.FirstN", "(list as list, countOrCondition as any) as any", c =>
        {
            var list = c.List(0);
            if (c[1] is MFunction condition)
                return Same(list, () => list.Items.TakeWhile(i => Holds(condition, i.Value)));
            var count = c.Has(1) ? Count(c, 1) : throw NoCount(c);
            return Same(list, () => list.Items.Take(count));
        });
        to.Function("List.LastN", "(list as list, optional countOrCondition as any) as any", c =>
        {
            var list = c.List(0);
            if (c[1] is MFunction condition)
            {
                var items = list.ToArray();
                return MList.Of(items[Trailing(items, condition)..]);
            }
            var count = c.Has(1) ? Count(c, 1) : throw NoCount(c);
            return MList.Of([.. list.Items.TakeLast(count)]);
        });
        LibraryCode skip = c =>
        {
            var list = c.List(0);
            if (c[1] is MFunction condition)
                return Same(list, () => list.Items.SkipWhile(i => Holds(condition, i.Value)));
            var count = c.Has(1) ? Count(c, 1) : 1;
            return Same(list, () => list.Items.Skip(count));
        };
        to.Function("List.Skip", "(list as list, optional countOrCondition as any) as list", skip);
        to.Function("List.RemoveFirstN", "(list as list, optional countOrCondition as any) as list", c => skip(c));
        to.Function("List.RemoveLastN", "(list as list, optional countOrCondition as any) as list", c =>
        {
            var list = c.List(0);
            if (c[1] is MFunction condition)
            {
                var items = list.ToArray();
                return MList.Of(items[..Trailing(items, condition)]);
            }
            var count = c.Has(1) ? Count(c, 1) : 1;
            return Kept(list, () => list.Items.SkipLast(count));
        });
        to.Function("List.Range", "(list as list, offset as number, optional count as nullable number) as list", c =>
        {
            var list = c.List(0);
            var offset = Count(c, 1);
            var count = c.Has(2) ? Count(c, 2) : int.MaxValue;
            return Same(list, () => list.Items.Skip(offset).Take(count));
        });
        to.Function("List.Alternate", "(list as list, count as number, optional repeatInterval as nullable number, optional offset as nullable number) as list", c =>
        {
            var list = c.List(0);
            var (count, keep, offset) = (Count(c, 1), c.Has(2) ? Count(c, 2) : 0, c.Has(3) ? Count(c, 3) : 0);
            return Same(list, () => list.Items.Where((_, i) => i < offset || (c.Has(2) ? keep > 0 && (i - offset) % ((long)count + keep) >= count : i - offset >= count)));
        });
        to.Function("List.Positions", "(list as list) as list", c => MList.Range(0, c.List(0).Count, c.Engine.Cancellation));
        to.Function("List.Split", "(list as list, pageSize as Int32.Type) as list", c =>
        {
            var list = c.List(0);
            var size = c.Whole(1);
            return size > 0 ? MList.Stream(() => list.Items.Chunk(size).Select(p => MList.Of(p).Typed(list.ItemType))) : throw Negative(c, 1);
        });
    }

    /// <summary>The one item of a list; null where it has none.</summary>
    static MValue? Only(MList list)
    {
        using var items = list.Items.GetEnumerator();
        if (!items.MoveNext())
            return null;
        var only = items.Current;
        return !items.MoveNext() ? only.Value : throw MException.Expression("The list has more than one item.", list);
    }

    /// <summary>Where the items at the end of a list begin that all meet a condition.</summary>
    static int Trailing(MReference[] items, MFunction condition)
    {
        var at = items.Length;
        while (at > 0 && Holds(condition, items[at - 1].Value))
            at--;
        return at;
    }

    static MException NoCount(Call call) => MException.Expression("A number of items or a condition is asked for.", call[0]);

    static MException Negative(Call call, int parameter) => MException.Expression("The number must not be negative.", call[parameter]);

    /// <summary>A number of items: whole and not negative.</summary>
    static int Count(Call call, int parameter) => call.Whole(parameter) is var count && count >= 0 ? count : throw Negative(call, parameter);

    /// <summary>Items of a list as a list of the same type; worked out as somebody goes through them, or now where the source is short.</summary>
    static MList Same(MList source, Func<IEnumerable<MReference>> items) => Kept(source, items).Typed(source.ItemType);

    /// <summary>The same without the type of the items: the functions differ in whether they keep it (all measured).</summary>
    static MList Kept(MList source, Func<IEnumerable<MReference>> items) => source.TryCount(out var count) && count <= Short ? MList.Of([.. items()]) : MList.Stream(items);

    static MList Same(MList source, IEnumerable<MReference> items) => MList.Of([.. items]).Typed(source.ItemType);

    /// <summary>Lists up to this length are kept once somebody made them; longer ones stay streams.</summary>
    const int Short = 4096;

    // --- Looking for items ----------------------------------------------------------------------------------------

    static void Searches(LibraryBuilder to)
    {
        to.Function("List.Contains", "(list as list, value as any, optional equationCriteria as any) as logical", c =>
        {
            var equation = Equation.Of(c[2]);
            var wanted = equation.Key(c[1]);
            return MLogical.Of(c.List(0).Values.Any(v => equation.Equality.Equals(equation.Key(v), wanted)));
        });
        to.Function("List.ContainsAll", "(list as list, values as list, optional equationCriteria as any) as logical", c =>
        {
            var equation = Equation.Of(c[2]);
            var there = Keys(c.List(0), equation);
            return MLogical.Of(c.List(1).Values.All(v => there.Contains(equation.Key(v))));
        });
        to.Function("List.ContainsAny", "(list as list, values as list, optional equationCriteria as any) as logical", c =>
        {
            var equation = Equation.Of(c[2]);
            var isWanted = equation.Among(c.List(1));
            return MLogical.Of(c.List(0).Values.Any(v => isWanted(equation.Key(v))));
        });
        to.Function("List.PositionOf", "(list as list, value as any, optional occurrence as nullable number, optional equationCriteria as any) as any", c =>
        {
            var occurrence = TextLibrary.OccurrenceOf(c, 2);
            var equation = Equation.Of(c[3]);
            var wanted = equation.Key(c[1]);
            return Places(c.List(0).Values, v => equation.Equality.Equals(equation.Key(v), wanted), occurrence);
        });
        to.Function("List.PositionOfAny", "(list as list, values as list, optional occurrence as nullable number, optional equationCriteria as any) as any", c =>
        {
            var occurrence = TextLibrary.OccurrenceOf(c, 2);
            var equation = Equation.Of(c[3]);
            var isWanted = equation.Among(c.List(1));
            return Places(c.List(0).Values, v => isWanted(equation.Key(v)), occurrence);
        });
        to.Function("List.FindText", "(list as list, text as text) as list", c =>
        {
            var (list, text) = (c.List(0), c.Text(1));
            return Kept(list, () => list.Items.Where(i => Finds(i.Value, text)));
        });
    }

    /// <summary>Whether a text is somewhere in a value: in a text, a field of a record, an item of a list, but not in a table or a number (measured).</summary>
    internal static bool Finds(MValue value, string text) => value switch
    {
        MText found => found.Text.Contains(text, StringComparison.Ordinal),
        MRecord record => record.Fields.ToArray().Any(f => Finds(f.Value, text)),
        MList inner => inner.Values.Any(i => Finds(i, text)),
        _ => false,
    };

    static HashSet<MValue> Keys(MList list, Equation equation) => new(list.Values.Select(equation.Key), equation.Equality);

    /// <summary>Where among some values those are that are looked for: the first, the last (-1 where there is none) or a list of all.</summary>
    internal static MValue Places(IEnumerable<MValue> values, Func<MValue, bool> found, TextLibrary.Occurrence occurrence)
    {
        var places = values.Select((v, i) => (Found: found(v), Place: i)).Where(p => p.Found).Select(p => p.Place);
        return occurrence switch
        {
            TextLibrary.Occurrence.All => MList.Of([.. places.Select(p => MNumber.Of(p))]),
            TextLibrary.Occurrence.Last => MNumber.Of(places.LastOrDefault(-1)),
            _ => MNumber.Of(places.FirstOrDefault(-1)),
        };
    }

    // --- Choosing and changing ------------------------------------------------------------------------------------

    static void Changes(LibraryBuilder to)
    {
        to.Function("List.Select", "(list as list, selection as function) as list", c =>
        {
            var (list, selection) = (c.List(0), c.Callback(1));
            return Kept(list, () => list.Items.Where(i => Holds(selection, i.Value)));
        });
        to.Function("List.Transform", "(list as list, transform as function) as list", c =>
        {
            var (list, transform) = (c.List(0), c.Callback(1));
            if (list.TryCount(out var count) && count <= Short)
                return MList.Of([.. list.Items.Select(Changed)]);
            return MList.Stream(() => list.Items.Select(Changed));

            MReference Changed(MReference item) => MDelayed.Of(() => transform.Invoke(item.Value));
        });
        to.Function("List.TransformMany", "(list as list, collectionTransform as function, resultTransform as function) as list", c =>
        {
            var (list, many, result) = (c.List(0), c.Callback(1), c.Callback(2));
            return MList.Stream(() => list.Items.SelectMany(i => many.Invoke(i.Value) is var inner && inner is MList items ? items.Items : throw MException.NotOfType(inner, MType.List),
                (i, j) => MDelayed.Of(() => result.Invoke(i.Value, j.Value))));
        });
        to.Function("List.RemoveItems", "(list1 as list, list2 as list) as list", c =>
        {
            var gone = Keys(c.List(1), Equation.Of(MNull.Value));
            var list = c.List(0);
            return Kept(list, () => list.Items.Where(i => !gone.Contains(i.Value)));
        });
        to.Function("List.RemoveMatchingItems", "(list1 as list, list2 as list, optional equationCriteria as any) as list", c =>
        {
            var equation = Equation.OfSets(c[2]);
            var gone = Keys(c.List(1), equation);
            var list = c.List(0);
            return Kept(list, () => list.Items.Where(i => !gone.Contains(equation.Key(i.Value))));
        });
        to.Function("List.RemoveNulls", "(list as list) as list", c =>
        {
            var list = c.List(0);
            return Kept(list, () => list.Items.Where(i => !i.Value.IsNull));
        });
        to.Function("List.RemoveRange", "(list as list, index as number, optional count as nullable number) as list", c =>
        {
            var list = c.List(0);
            var (index, count) = (Count(c, 1), c.Has(2) ? Count(c, 2) : 1);
            var items = list.ToArray();
            return index <= items.Length && count <= items.Length - index ? MList.Of([.. items[..index], .. items[(index + count)..]]) : throw Outside(c);
        });
        to.Function("List.InsertRange", "(list as list, index as number, values as list) as list", c =>
        {
            var items = c.List(0).ToArray();
            var index = Count(c, 1);
            return index <= items.Length ? MList.Of([.. items[..index], .. c.List(2).Items, .. items[index..]]) : throw Outside(c);
        });
        to.Function("List.ReplaceRange", "(list as list, index as number, count as number, replaceWith as list) as list", c =>
        {
            var items = c.List(0).ToArray();
            var (index, count) = (Count(c, 1), Count(c, 2));
            return index <= items.Length && count <= items.Length - index ? MList.Of([.. items[..index], .. c.List(3).Items, .. items[(index + count)..]]) : throw Outside(c);
        });
        to.Function("List.ReplaceMatchingItems", "(list as list, replacements as list, optional equationCriteria as any) as list", c =>
        {
            var equation = Equation.OfSets(c[2]);
            var changes = new Dictionary<MValue, MReference>(equation.Equality);
            foreach (var pair in c.List(1).Values)
            {
                var parts = (pair as MList ?? throw MException.NotOfType(pair, MType.List)).ToArray();
                if (parts.Length != 2)
                    throw MException.Expression("A replacement is a list of the old and the new value.", c[1]);
                changes.TryAdd(equation.Key(parts[0].Value), parts[1]);
            }
            var list = c.List(0);
            return MList.Stream(() => list.Items.Select(i => changes.TryGetValue(equation.Key(i.Value), out var other) ? other : i));
        });
        to.Function("List.ReplaceValue", "(list as list, oldValue as any, newValue as any, replacer as function) as list", c =>
        {
            var (list, old, other, replacer) = (c.List(0), c[1], c[2], c.Callback(3));
            return MList.Stream(() => list.Items.Select(i => MDelayed.Of(() => Replaced(replacer, i.Value, old, other))));
        });
        to.Function("List.Reverse", "(list as list) as list", c => MList.Of([.. Enumerable.Reverse(c.List(0).ToArray())]));
        to.Function("List.Combine", "(lists as list) as list", c =>
        {
            var lists = c.List(0);
            return MList.Stream(() => lists.Values.SelectMany(l => l is MList list ? list.Items : throw MException.NotOfType(l, MType.List)), () => TypeOf(lists));
        });
        to.Function("List.Repeat", "(list as list, count as number) as list", c =>
        {
            var (list, count, cancel) = (c.List(0), Count(c, 1), c.Engine.Cancellation);
            return MList.Stream(() => Again(list, count, cancel));
        });
        to.Function("List.Buffer", "(list as list) as list", c =>
        {
            var items = c.List(0).ToArray();
            foreach (var item in items)
                _ = item.Value;
            return Same(c.List(0), items);
        });
        to.Function("List.Zip", "(lists as list) as list", c =>
        {
            var lists = c.List(0).Values.Select(l => (l as MList ?? throw MException.NotOfType(l, MType.List)).ToArray()).ToArray();
            var length = lists.Length == 0 ? 0 : lists.Max(l => l.Length);
            return MList.Of([.. Enumerable.Range(0, length).Select(i => MList.Of([.. lists.Select(l => i < l.Length ? l[i] : MNull.Value)]))]);
        });
    }

    /// <summary>The type of some lists together; no list at all is one of nothing (measured: {none}).</summary>
    static MType TypeOf(MList lists)
    {
        var type = MType.None;
        var first = true;
        foreach (var value in lists.Values)
        {
            var item = (value as MList ?? throw MException.NotOfType(value, MType.List)).ItemType;
            type = first ? item : MType.Joined(type, item);
            first = false;
            if (type.Same(MType.Any))
                return MType.List;
        }
        return MListType.Of(type);
    }

    /// <summary>What a function puts in the place of a value; where it raises an error the value stays (measured, also why a text is not replaced in what is none).</summary>
    internal static MValue Replaced(MFunction replacer, MValue value, MValue old, MValue other)
    {
        try
        {
            return replacer.Invoke(value, old, other);
        }
        catch (MException error) when (!error.EndsRun)
        {
            return value;
        }
    }

    static MException Outside(Call call) => MException.Expression("The place lies outside of the list.", call[0]);

    static IEnumerable<MReference> Again(MList list, int count, CancellationToken cancel)
    {
        for (var i = 0; i < count; i++)
        {
            cancel.ThrowIfCancellationRequested();
            foreach (var item in list.Items)
                yield return item;
        }
    }

    // --- As sets --------------------------------------------------------------------------------------------------

    static void Sets(LibraryBuilder to)
    {
        to.Function("List.Distinct", "(list as list, optional equationCriteria as any) as list", c =>
        {
            var (list, equation) = (c.List(0), Equation.OfSets(c[1]));
            return Same(list, () =>
            {
                var seen = new HashSet<MValue>(equation.Equality);
                return list.Items.Where(i => seen.Add(equation.Key(i.Value)));
            });
        });
        // Sets with items that may be there more than once: each finds one like it in the other list.
        to.Function("List.Union", "(lists as list, optional equationCriteria as any) as list", c =>
        {
            var equation = Equation.OfSets(c[1]);
            var all = new List<MReference>();
            var counts = new Dictionary<MValue, int>(equation.Equality);
            foreach (var next in c.List(0).Values)
            {
                var here = new Dictionary<MValue, int>(equation.Equality);
                foreach (var item in (next as MList ?? throw MException.NotOfType(next, MType.List)).Items)
                {
                    // What is not the same as itself is not found again and is left out (measured with #nan).
                    var key = equation.Key(item.Value);
                    if (!equation.Equality.Equals(key, key))
                        continue;
                    var times = here.GetValueOrDefault(key) + 1;
                    here[key] = times;
                    if (times <= counts.GetValueOrDefault(key))
                        continue;
                    counts[key] = times;
                    all.Add(item);
                }
            }
            return MList.Of([.. all]);
        });
        to.Function("List.Intersect", "(lists as list, optional equationCriteria as any) as list", c =>
        {
            var equation = Equation.OfSets(c[1]);
            MReference[]? all = null;
            foreach (var next in c.List(0).Values)
            {
                var list = next as MList ?? throw MException.NotOfType(next, MType.List);
                if (all == null)
                {
                    all = list.ToArray();
                    continue;
                }
                var counts = Counted(list, equation);
                all = [.. all.Where(i => Taken(counts, equation.Key(i.Value)))];
            }
            return MList.Of(all ?? []);
        });
        to.Function("List.Difference", "(list1 as list, list2 as list, optional equationCriteria as any) as list", c =>
        {
            var equation = Equation.OfSets(c[2]);
            var counts = Counted(c.List(1), equation);
            return MList.Of([.. c.List(0).Items.Where(i => !Taken(counts, equation.Key(i.Value)))]);
        });
    }

    static Dictionary<MValue, int> Counted(MList list, Equation equation)
    {
        var counts = new Dictionary<MValue, int>(equation.Equality);
        foreach (var value in list.Values)
        {
            var key = equation.Key(value);
            counts[key] = counts.GetValueOrDefault(key) + 1;
        }
        return counts;
    }

    static bool Taken(Dictionary<MValue, int> counts, MValue key)
    {
        if (counts.GetValueOrDefault(key) is var left && left == 0)
            return false;
        counts[key] = left - 1;
        return true;
    }

    // --- In order -------------------------------------------------------------------------------------------------

    static void Orders(LibraryBuilder to)
    {
        to.Function("List.Sort", "(list as list, optional comparisonCriteria as any) as list", c => Same(c.List(0), Ordering.Of(c[1]).Sorted(c.List(0).ToArray(), c.Engine.Cancellation)));
        to.Function("List.Max", "(list as list, optional default as any, optional comparisonCriteria as any, optional includeNulls as nullable logical) as any", c => Extreme(c, -1));
        to.Function("List.Min", "(list as list, optional default as any, optional comparisonCriteria as any, optional includeNulls as nullable logical) as any", c => Extreme(c, 1));
        to.Function("List.MaxN", "(list as list, countOrCondition as any, optional comparisonCriteria as any, optional includeNulls as nullable logical) as list", c => Extremes(c, true));
        to.Function("List.MinN", "(list as list, countOrCondition as any, optional comparisonCriteria as any, optional includeNulls as nullable logical) as list", c => Extremes(c, false));
        to.Function("List.Median", "(list as list, optional comparisonCriteria as any) as any", c =>
        {
            var items = Ordering.Of(c[1]).Sorted([.. c.List(0).Items.Where(i => !i.Value.IsNull)], c.Engine.Cancellation);
            if (items.Length == 0)
                return MNull.Value;
            var (low, high) = (items[(items.Length - 1) / 2].Value, items[items.Length / 2].Value);
            // Between two dates there is none here (measured), though there is one for percentiles.
            return items.Length % 2 == 1 || low is MDate || !items.All(i => i.Value.Kind == low.Kind) ? low : Between(low, high, 0.5);
        });
        to.Function("List.Percentile", "(list as list, percentiles as any, optional options as nullable [optional PercentileMode = nullable number, optional Precision = nullable number]) as any", Percentile);
        to.Function("List.Mode", "(list as list, optional equationCriteria as any) as any", c => Modes(c) is { Count: > 0 } modes ? modes[^1].Value : MNull.Value);
        to.Function("List.Modes", "(list as list, optional equationCriteria as any) as list", c => MList.Of([.. Modes(c)]));
    }

    /// <summary>The largest or smallest item; nulls count only where the call says so.</summary>
    static MValue Extreme(Call call, int sign)
    {
        var ordering = Ordering.Of(call[2]);
        MValue? best = null;
        foreach (var value in call.List(0).Values)
        {
            if (value.IsNull && !call.Logical(3))
                continue;
            if (best == null || ordering.Compare(value, best) * sign < 0)
                best = value;
        }
        return best ?? call[1];
    }

    static MList Extremes(Call call, bool largest)
    {
        var (ordering, cancel) = (Ordering.Of(call[2]), call.Engine.Cancellation);
        var items = call.List(0).Items.Where(i => call.Logical(3) || !i.Value.IsNull);
        if (call[1] is not MFunction condition)
            return MList.Of(Ordering.First(items, Count(call, 1), Compare, cancel));
        var sorted = items.ToArray();
        Ordering.Sort(sorted, Compare, cancel);
        return MList.Of([.. sorted.TakeWhile(i => Holds(condition, i.Value))]);

        int Compare(MReference a, MReference b) => largest ? ordering.Compare(b.Value, a.Value) : ordering.Compare(a.Value, b.Value);
    }

    /// <summary>A value between two of a kind, a part of the way from the first to the second; the first where the kind has none between.</summary>
    static MValue Between(MValue low, MValue high, double part) => (low, high) switch
    {
        (MNumber a, MNumber b) => MNumber.Of(a.Double + (b.Double - a.Double) * part),
        (MDuration or MDate or MTime or MDateTime or MDateTimeZone, _) when low.Kind == high.Kind => MOperators.Add(low, MOperators.Multiply(MOperators.Subtract(high, low), MNumber.Of(part))),
        _ => low,
    };

    static MValue Percentile(Call call)
    {
        var mode = call[2] is MRecord options && options.Find("PercentileMode") is { IsNull: false } given ? Call.Whole(given) : 1;
        if (mode is < 1 or > 4)
            throw MException.Expression("The number stands for no way to find percentiles.", MNumber.Of(mode));
        if (call[2] is MRecord all && all.Names.FirstOrDefault(n => n is not ("PercentileMode" or "Precision")) is { } unknown)
            throw MException.Expression($"There is no option \"{unknown}\".");
        MReference[] items = [.. call.List(0).Items.Where(i => !i.Value.IsNull)];
        if (items.FirstOrDefault(i => i.Value is not (MNumber or MDuration or MDate or MTime or MDateTime or MDateTimeZone)) is { } other)
            throw MException.Expression("The value has no place between others.", other.Value);
        items = Ordering.Of(MNull.Value).Sorted(items, call.Engine.Cancellation);
        return call[1] switch
        {
            MNumber one => At(one),
            MList { Count: 0 } none => throw new MException("Parameter.Error", "No percentile is asked for.", none),
            MList many => MList.Of([.. many.Values.Select(At)]),
            _ => throw MException.NotOfType(call[1], MType.Number),
        };

        MValue At(MValue percentile)
        {
            var part = (percentile as MNumber ?? throw MException.NotOfType(percentile, MType.Number)).Double;
            if (!(part is >= 0 and <= 1))
                throw MException.Expression("A percentile lies between 0 and 1.", percentile);
            if (items.Length == 0)
                return MNull.Value;
            var place = mode switch
            {
                2 => part * (items.Length + 1) - 1,
                3 => Math.Max(Math.Ceiling(part * items.Length), 1) - 1,
                _ => part * (items.Length - 1),
            };
            if (place < 0 || place > items.Length - 1)
                return MNull.Value;
            var below = (int)Math.Floor(place);
            return place == below ? items[below].Value : Between(items[below].Value, items[below + 1].Value, place - below);
        }
    }

    /// <summary>What stands for #nan where items are counted: there it is the same as itself (measured).</summary>
    static readonly MValue NoNumber = MFunction.Of(new MFunctionType(MKeys.Empty, [], 0, MType.Any), _ => MNull.Value);

    /// <summary>The items that are there most often, one of each.</summary>
    static List<MReference> Modes(Call call)
    {
        var equation = Equation.OfSets(call[1]);
        var counts = new Dictionary<MValue, (MReference First, int Count, int Order)>(equation.Equality);
        foreach (var item in call.List(0).Items)
        {
            var key = equation.Key(item.Value) is var told && told is MNumber { Double: double.NaN } ? NoNumber : told;
            counts[key] = counts.TryGetValue(key, out var there) ? (there.First, there.Count + 1, there.Order) : (item, 1, counts.Count);
        }
        if (counts.Count == 0)
            return [];
        var most = counts.Values.Max(c => c.Count);
        return [.. counts.Values.Where(c => c.Count == most).OrderBy(c => c.Order).Select(c => c.First)];
    }

    // --- Sums and the like ----------------------------------------------------------------------------------------

    static void Sums(LibraryBuilder to)
    {
        to.Function("List.Sum", "(list as list, optional precision as nullable number) as any", c => Sum(c, 1, out _));
        to.Function("List.Average", "(list as list, optional precision as nullable number) as any", Average);
        to.Function("List.Product", "(numbersList as list, optional precision as nullable number) as nullable number", c =>
        {
            MValue product = MNull.Value;
            var exact = ValueLibrary.IsDecimal(c[1]);
            foreach (var value in c.List(0).Values.Where(v => !v.IsNull))
            {
                if (value is not MNumber)
                    throw MException.Operator("*", product.IsNull ? value : product, value);
                product = product.IsNull ? value.Bare : exact ? ValueLibrary.Exactly(product, value, decimal.Multiply, MOperators.Multiply) : MOperators.Multiply(product, value);
            }
            return product;
        });
        to.Function("List.StandardDeviation", "(numbersList as list) as nullable number", c =>
        {
            MValue[] values = [.. c.List(0).Values.Where(v => !v.IsNull)];
            if (values.Length == 0)
                return MNull.Value;
            if (values is [not MNumber, var next, ..])
            {
                // The errors show how it goes: the distance from the mean so far, times that from the new mean.
                var distance = MOperators.Subtract(next, values[0]);
                MOperators.Multiply(MOperators.Subtract(next, MOperators.Add(values[0], MOperators.Divide(distance, MNumber.Of(2)))), distance);
            }
            // The mean and the sum of the squares move along with each number: no difference of two large sums.
            var (mean, squares) = (0.0, 0.0);
            for (var i = 0; i < values.Length; i++)
            {
                if (values[i] is not MNumber number)
                    throw i == 0 ? MException.NotOfType(values[i], MType.Number) : MException.Operator("-", values[i], MNumber.Of(mean));
                var off = number.Double - mean;
                mean += off / (i + 1);
                squares += off * (number.Double - mean);
            }
            return MNumber.Of(values.Length == 1 ? 0 : Math.Sqrt(squares / (values.Length - 1)));
        });
        to.Function("List.Covariance", "(numberList1 as list, numberList2 as list) as nullable number", c =>
        {
            var (x, y) = (Numbers(c.List(0)), Numbers(c.List(1)));
            if (x.Length != y.Length)
                throw MException.Expression("Both lists need as many numbers.", MList.Of([.. (x.Length < y.Length ? x : y).Select(MNumber.Of)]));
            // The mean of the products without the product of the means: what is lost by that is lost in Excel too.
            return x.Length == 0 ? MNull.Value : MNumber.Of(Mean([.. x.Zip(y, (a, b) => a * b)]) - Mean(x) * Mean(y));
        });
        to.Function("List.Accumulate", "(list as list, seed as any, accumulator as function) as any", c =>
        {
            var (state, accumulator) = (c[1], c.Callback(2));
            foreach (var value in c.List(0).Values)
                state = accumulator.Invoke(state, value);
            return state;
        });
    }

    /// <summary>The numbers of a list, without what is null.</summary>
    static double[] Numbers(MList list) => [.. list.Values.Where(v => !v.IsNull).Select(v => (v as MNumber ?? throw MException.NotOfType(v, MType.Number)).Double)];

    /// <summary>The mean as Excel finds it, moving along with each number (measured by its last digits: the covariance of {1,2,3} with itself is 0.66666666666666607).</summary>
    static double Mean(double[] numbers)
    {
        var mean = 0.0;
        for (var i = 0; i < numbers.Length; i++)
            mean += (numbers[i] - mean) / (i + 1);
        return mean;
    }

    /// <summary>The sum of what is not null; null where nothing is. What the first is the others have to go with.</summary>
    static MValue Sum(Call call, int precision, out long count)
    {
        MValue sum = MNull.Value;
        count = 0;
        var exact = ValueLibrary.IsDecimal(call[precision]);
        foreach (var value in call.List(0).Values)
        {
            if (value.IsNull)
                continue;
            count++;
            if (sum.IsNull)
                sum = value switch
                {
                    MNumber number => exact ? number.Bare : MNumber.Of(number.Double),
                    MDuration or MDate or MTime or MDateTime or MDateTimeZone => value.Bare,
                    _ => throw MException.Operator("-", value, value),
                };
            else if (sum is MNumber && value is not MNumber)
                throw MException.NotOfType(value, MType.Number);
            else
                sum = exact ? ValueLibrary.Exactly(sum, value, decimal.Add, MOperators.Add) : MOperators.Add(sum, value);
        }
        return sum;
    }

    static MValue Average(Call call)
    {
        var first = call.List(0).Values.FirstOrDefault(v => !v.IsNull);
        switch (first)
        {
            case null:
                return MNull.Value;
            case MNumber when ValueLibrary.IsDecimal(call[1]):
                return ValueLibrary.Exactly(Sum(call, 1, out var all), MNumber.Of(all), decimal.Divide, MOperators.Divide);
            case MNumber:
                return MNumber.Of(Mean([.. call.List(0).Values.Where(v => !v.IsNull).Select(v => v is MNumber number ? number.Double : throw MException.Operator("-", v, first))]));
            case MDuration:
                return MOperators.Divide(Sum(call, 1, out var count), MNumber.Of(count));
            case MDate or MTime or MDateTime or MDateTimeZone:
            {
                // Moments have no sum, but the lengths from the first of them to the others do.
                var (ticks, items) = (0.0, 0L);
                foreach (var value in call.List(0).Values.Where(v => !v.IsNull))
                {
                    ticks += ((MDuration)MOperators.Subtract(value, first)).Length.Ticks;
                    items++;
                }
                return MOperators.Add(first, new MDuration(new TimeSpan((long)(ticks / items))));
            }
            default:
                throw MException.Operator("-", first, first);
        }
    }

    // --- Made from a rule -----------------------------------------------------------------------------------------

    static void Rules(LibraryBuilder to)
    {
        to.Function("List.Generate", "(initial as function, condition as function, next as function, optional selector as nullable function) as list", c =>
        {
            var (initial, condition, next, selector, cancel) = (c.Callback(0), c.Callback(1), c.Callback(2), c[3] as MFunction, c.Engine.Cancellation);
            return MList.Stream(Made);

            IEnumerable<MReference> Made()
            {
                for (var state = initial.Invoke(); condition.Invoke(state) is var goesOn && (goesOn as MLogical ?? throw MException.NotOfType(goesOn, MType.Logical)).IsTrue; state = next.Invoke(state))
                {
                    cancel.ThrowIfCancellationRequested();
                    var now = state;
                    yield return selector == null ? now : MDelayed.Of(() => selector.Invoke(now));
                }
            }
        });
        to.Function("List.Numbers", "(start as number, count as number, optional increment as nullable number) as list", c =>
        {
            var (start, step, cancel) = (c.Number(0), c.Number(2, 1), c.Engine.Cancellation);
            return Row(c, i => MNumber.Of(start + i * step));
        });
        Moments("List.Dates", "date");
        Moments("List.Times", "time");
        Moments("List.DateTimes", "datetime");
        Moments("List.DateTimeZones", "datetimezone");
        Moments("List.Durations", "duration");
        to.Function("List.Random", "(count as number, optional seed as nullable number) as list", c =>
        {
            // The numbers are made as they are asked for: a list may be told to have two thousand million of them. Who reads
            // it again finds the same ones.
            var (count, seed, cancel) = (Count(c, 0), c.Has(1) ? c.Whole(1) : c.Engine.Answers.Random.Next(), c.Engine.Cancellation);
            return MList.Stream(Numbers);

            IEnumerable<MReference> Numbers()
            {
                var random = new Random(seed);
                for (var i = 0; i < count; i++)
                {
                    if ((i & 0xFFF) == 0xFFF)
                        cancel.ThrowIfCancellationRequested();
                    yield return MNumber.Of(random.NextDouble());
                }
            }
        });
        to.Function("List.ConformToPageReader", "(list as list, optional options as nullable record) as table", c =>
        {
            // A table with a table for each item, the form pages of a source have: tables as they are, a record as rows of
            // its fields, a list as rows of its items, all else in one row. A function gives the page: it is called with
            // the one before, null for the first, or with nothing where it takes nothing (measured: {1, (x) => x, () => 5}).
            var (list, layout) = (c.List(0), MTableType.OfAny(MKeys.Of("Result")));
            if (c[1] is MRecord { Count: > 0 } options)
                throw MException.Expression($"There is no option \"{options.Names[0]}\" for pages.");
            return MTable.Stream(layout, Pages);

            IEnumerable<MRecord> Pages()
            {
                MValue before = MNull.Value;
                foreach (var value in list.Values)
                {
                    before = Page(value is not MFunction next ? value : next.Signature.Names.Count == 0 ? next.Invoke() : next.Invoke(before));
                    yield return new MRecord(layout.Columns, before);
                }
            }

            static MTable Page(MValue value)
            {
                switch (value)
                {
                    case MTable table:
                        return table;
                    case MRecord record:
                        return RecordLibrary.Table(record);
                    case MList items:
                        var rows = MTableType.OfAny(MKeys.Of("Value"));
                        return MTable.Stream(rows, () => items.Items.Select(item => new MRecord(rows.Columns, item)));
                    default:
                        var page = MTableType.Of(MRecordType.Of(MKeys.Of("Value"), [value.Type]));
                        return MTable.Of(page, [new MRecord(page.Columns, value)]);
                }
            }
        });

        void Moments(string name, string kind) => to.Function(name, $"(start as {kind}, count as number, step as duration) as list", c =>
        {
            var (start, step) = (c[0], c[2]);
            return Row(c, i => i == 0 ? start : MOperators.Add(start, MOperators.Multiply(step, MNumber.Of(i))));
        });

        static MList Row(Call call, Func<int, MValue> item)
        {
            var (count, cancel) = (Count(call, 1), call.Engine.Cancellation);
            return MList.Stream(Items);

            IEnumerable<MReference> Items()
            {
                for (var i = 0; i < count; i++)
                {
                    if ((i & 0xFFF) == 0xFFF)
                        cancel.ThrowIfCancellationRequested();
                    yield return item(i);
                }
            }
        }
    }
}
