namespace FreeSlate.Mashup;

/// <summary>Rows joined and brought together by texts that are alike, not the same, as Excel's answers show it (questions/m/tables-fuzzy.txt).</summary>
static class TableFuzzy
{
    const string Options =
        "optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table";

    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.FuzzyJoin",
            $"(table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinOptions as nullable [optional ConcurrentRequests = nullable number, optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional NumberOfMatches = nullable number, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table",
            Join);
        to.Function("Table.FuzzyNestedJoin",
            $"(table1 as table, key1 as any, table2 as table, key2 as any, newColumnName as text, optional joinKind as nullable number, optional joinOptions as nullable [optional ConcurrentRequests = nullable number, optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional NumberOfMatches = nullable number, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table",
            Nested);
        to.Function("Table.FuzzyGroup", $"(table as table, key as any, aggregatedColumns as list, optional options as nullable [{Options}]) as table", Grouped);
        to.Function("Table.AddFuzzyClusterColumn", $"(table as table, columnName as text, newColumnName as text, optional options as nullable [{Options}]) as table", Clustered);
    }

    // --- What was asked for ------------------------------------------------------------------------------------------------

    static FuzzyOptions Read(Call call, int parameter, bool joins)
    {
        if (call[parameter] is not MRecord given)
            return new FuzzyOptions();
        foreach (var name in given.Names)
        {
            if (name is not ("Culture" or "IgnoreCase" or "IgnoreSpace" or "SimilarityColumnName" or "Threshold" or "TransformationTable") && !(joins && name is "ConcurrentRequests" or "NumberOfMatches"))
                throw MException.Expression($"There is no option \"{name}\" here.", MNull.Value);
        }
        // The culture has no part in it: the words of a table are the same for each that was tried.
        if (given.Option("Culture") is not (null or MText))
            throw MException.NotOfType(given.Option("Culture")!, MType.Text);
        if (Number("ConcurrentRequests") is < 1 or > 8)
            throw MException.Expression("ConcurrentRequests goes from 1 to 8.", given.Option("ConcurrentRequests")!);
        var most = Number("NumberOfMatches");
        if (most < 0)
            throw MException.Expression("NumberOfMatches is not below 0.", given.Option("NumberOfMatches")!);
        var ignoresCase = Logical("IgnoreCase");
        return new FuzzyOptions
        {
            Threshold = given.Option("Threshold") switch { null => 0.8, MNumber number => Math.Max(0, number.Double), var other => throw MException.NotOfType(other, MType.Number) },
            IgnoresCase = ignoresCase,
            IgnoresSpace = Logical("IgnoreSpace"),
            Most = (int)Math.Min(most ?? int.MaxValue, int.MaxValue),
            Name = given.Option("SimilarityColumnName") switch { null => null, MText text => text.Text, var other => throw MException.NotOfType(other, MType.Text) },
            Phrases = given.Option("TransformationTable") switch { null => [], MTable table => Phrases(table, ignoresCase), var other => throw MException.NotOfType(other, MType.Named["Table.Type"]) },
        };

        long? Number(string name) => given.Option(name) is { } value ? Call.Whole(value) : null;

        bool Logical(string name) => given.Option(name) switch { null => true, MLogical logical => logical.IsTrue, var other => throw MException.NotOfType(other, MType.Logical) };
    }

    /// <summary>What stands for what: two columns of texts, From and To; others are passed over.</summary>
    static List<(string[], string[])> Phrases(MTable table, bool ignoresCase)
    {
        var places = new[] { "From", "To" }.Select(n => table.Columns.IndexOf(n)).ToArray();
        if (places.Any(p => p < 0 || !IsText(table, p)))
            throw MException.Expression("A table of transformations has the columns From and To, both of type text.", MNull.Value);
        var phrases = new List<(string[], string[])>();
        foreach (var row in table.Rows)
        {
            var (from, to) = (Phrase(row.TakenOut[places[0]].Value), Phrase(row.TakenOut[places[1]].Value));
            if (from.Length > 0 && to.Length > 0)
                phrases.Add((from, to));
        }
        return phrases;

        string[] Phrase(MValue value)
        {
            var words = new List<FuzzyWord>();
            FuzzyWords.Add(words, value is MText text ? text.Text : throw MException.Expression("A table of transformations has a text in each cell.", MNull.Value), 0, ignoresCase);
            return [.. words.Select(w => w.Text)];
        }
    }

    static bool IsText(MTable table, int place) => table.Layout.Row.Fields[place].Type.NonNullable.Is(MType.Text);

    /// <summary>The columns two tables or the rows of one are compared by, which hold texts by their type.</summary>
    static int[] Keys(MTable table, List<string> names)
    {
        var places = TableTools.Places(table, names);
        if (names.Count == 0 || Array.Exists(places, p => !IsText(table, p)))
            throw MException.Expression("Only columns of type text are compared by likeness.", MNull.Value);
        return places;
    }

    /// <summary>The words of a row in some columns; none for what is no text.</summary>
    static FuzzyWord[] Words(MRecord row, int[] places, bool ignoresCase)
    {
        var words = new List<FuzzyWord>();
        for (var i = 0; i < places.Length; i++)
        {
            if (row[places[i]].Value is MText text)
                FuzzyWords.Add(words, text.Text, i, ignoresCase);
        }
        return [.. words];
    }

    // --- Joining -------------------------------------------------------------------------------------------------------------

    /// <summary>What a join is of; a side is missing in a row where that was found nowhere.</summary>
    sealed record Joining(MTable Left, int[] LeftKeys, MTable Right, int[] RightKeys, JoinKind Kind, FuzzyOptions Options, CancellationToken Cancel)
    {
        public bool LeftMayMiss => Kind is JoinKind.RightOuter or JoinKind.FullOuter or JoinKind.RightAnti;
        public bool RightMayMiss => Kind is JoinKind.LeftOuter or JoinKind.FullOuter or JoinKind.LeftAnti;

        /// <summary>The rows, by their places; for a left outer join in the order of the left table, else the most alike first, then what was found nowhere.</summary>
        public IEnumerable<(MRecord? Left, int LeftPlace, MRecord? Right, double? Likeness)> Rows()
        {
            MRecord[] rights = [.. Right.Rows.Select(r => r.TakenOut)];
            var texts = new FuzzyTexts([.. rights.Select(r => Words(r, RightKeys, Options.IgnoresCase))], Options, Cancel);
            var found = new List<(MRecord Left, int Place, int Right, double Likeness)>();
            var isFound = new bool[rights.Length];
            var alone = new List<(MRecord Row, int Place)>();
            var place = -1;
            foreach (var row in Left.Rows)
            {
                place++;
                Cancel.ThrowIfCancellationRequested();
                var left = row.TakenOut;
                var likes = texts.Like(Words(left, LeftKeys, Options.IgnoresCase));
                foreach (var (right, likeness) in likes)
                {
                    isFound[right] = true;
                    if (Kind == JoinKind.LeftOuter)
                        yield return (left, place, rights[right], likeness);
                    else if (Kind is not (JoinKind.LeftAnti or JoinKind.RightAnti))
                        found.Add((left, place, right, likeness));
                }
                if (likes.Count > 0)
                    continue;
                if (Kind is JoinKind.LeftOuter or JoinKind.LeftAnti)
                    yield return (left, place, null, null);
                else if (Kind == JoinKind.FullOuter)
                    alone.Add((left, place));
            }
            found.Sort((a, b) => a.Likeness != b.Likeness ? b.Likeness.CompareTo(a.Likeness) : a.Place != b.Place ? a.Place.CompareTo(b.Place) : a.Right.CompareTo(b.Right));
            foreach (var (left, at, right, likeness) in found)
                yield return (left, at, rights[right], likeness);
            foreach (var (left, at) in alone)
                yield return (left, at, null, null);
            for (var i = 0; LeftMayMiss && i < rights.Length; i++)
            {
                if (!isFound[i])
                    yield return (null, -1, rights[i], null);
            }
        }
    }

    static Joining Joined(Call call, int kindAt, JoinKind usual)
    {
        var (left, right) = (call.Table(0), call.Table(2));
        var kind = !call.Has(kindAt) ? usual : Call.Whole(call[kindAt]) switch
        {
            >= 0 and <= 5 and var number => (JoinKind)number,
            6 or 7 => throw MException.Expression("There are no semi joins by likeness.", MNull.Value),
            _ => throw MException.Expression("The number stands for nothing here: JoinKind.Inner and its like do.", call[kindAt]),
        };
        var (ones, others) = (TableTools.Names(call[1]), TableTools.Names(call[3]));
        if (ones.Count != others.Count)
            throw MException.Expression("The keys of both tables need as many columns.", MList.OfTexts(others));
        return new Joining(left, Keys(left, ones), right, Keys(right, others), kind, Read(call, kindAt + 1, true), call.Engine.Cancellation);
    }

    static MField[] Fields(MTable table, bool mayMiss) => mayMiss ? [.. table.Layout.Row.Fields.Select(f => f with { Type = f.Type.Nullable })] : [.. table.Layout.Row.Fields];

    static MReference Likeness(double? likeness) => likeness is { } some ? MNumber.Of(FuzzyTexts.Shown(some, false)) : MNull.Value;

    static MValue Join(Call call)
    {
        var join = Joined(call, 4, JoinKind.Inner);
        var (left, right) = (join.Left, join.Right);
        // A key both sides call the same is there once in an inner join, and an error in all others.
        var merged = Enumerable.Range(0, join.Kind == JoinKind.Inner ? join.RightKeys.Length : 0).Where(i => left.Columns[join.LeftKeys[i]] == right.Columns[join.RightKeys[i]]).Select(i => join.RightKeys[i]).ToHashSet();
        int[] places = [.. Enumerable.Range(0, right.Columns.Count).Where(i => !merged.Contains(i))];
        if (places.Any(p => left.Columns.Contains(right.Columns[p])))
            throw MException.Expression("Both tables have a column of the same name.", right.Layout);
        var fields = Fields(right, join.RightMayMiss);
        var layout = MTableType.Of(MRecordType.Exactly(MKeys.Unique([.. left.Columns, .. places.Select(p => right.Columns[p])]), [.. Fields(left, join.LeftMayMiss), .. places.Select(p => fields[p])], false));
        if (join.Options.Name is { } name)
            layout = layout.And(name, MType.Number);
        var width = left.Columns.Count;
        return MTable.Stream(layout, () => join.Rows().Select(row =>
        {
            var cells = new MReference[layout.Columns.Count];
            Array.Fill(cells, MNull.Value);
            row.Left?.Fields.CopyTo(cells);
            for (var i = 0; row.Right != null && i < places.Length; i++)
                cells[width + i] = row.Right[places[i]];
            if (join.Options.Name != null)
                cells[^1] = Likeness(row.Likeness);
            return new MRecord(layout.Columns, cells);
        }));
    }

    static MValue Nested(Call call)
    {
        var join = Joined(call, 5, JoinKind.LeftOuter);
        var name = call.Text(4);
        if (join.Left.Columns.Contains(name))
            throw MException.Twice(name);
        // The type says what the columns on the right are; the tables themselves say it for all kinds but the left outer one,
        // whose tables know nothing of it (measured).
        var said = Layout(false);
        var held = join.Kind == JoinKind.LeftOuter ? MTableType.OfAny(said.Columns) : Layout(join.RightMayMiss);
        var layout = join.Left.Layout.And(name, said.Nullable);
        return MTable.Stream(layout, Rows);

        MTableType Layout(bool mayMiss)
        {
            var layout = MTableType.Of(MRecordType.Exactly(join.Right.Columns, Fields(join.Right, mayMiss), false));
            return join.Options.Name is { } likeness ? layout.And(likeness, MType.Number) : layout;
        }

        MRecord Row(MRecord? right, double? likeness)
        {
            var cells = new MReference[held.Columns.Count];
            Array.Fill(cells, MNull.Value);
            right?.Fields.CopyTo(cells);
            if (join.Options.Name != null)
                cells[^1] = Likeness(likeness);
            return new MRecord(held.Columns, cells);
        }

        // One row for each on the left, in the order in which they come in the plain join.
        IEnumerable<MRecord> Rows()
        {
            var groups = new List<(MRecord? Left, List<MRecord> Rows)>();
            var places = new Dictionary<int, int>();
            foreach (var (left, place, right, likeness) in join.Rows())
            {
                if (!places.TryGetValue(place, out var at))
                {
                    places.Add(place, at = groups.Count);
                    groups.Add((left, []));
                }
                if (right != null || join.Kind != JoinKind.LeftOuter)
                    groups[at].Rows.Add(Row(right, likeness));
            }
            foreach (var (left, rows) in groups)
            {
                var table = MTable.Of(rows.Count == 0 ? MTableType.OfAny(MKeys.Empty) : held, rows);
                yield return new MRecord(layout.Columns, left == null ? [.. Enumerable.Repeat<MReference>(MNull.Value, layout.Columns.Count - 1), table] : [.. left.Fields, table]);
            }
        }
    }

    // --- Bringing together ----------------------------------------------------------------------------------------------------

    /// <summary>What rows were brought together.</summary>
    /// <param name="Rows">All rows of the table.</param>
    /// <param name="First">For each row the first with the same text.</param>
    /// <param name="Standing">For each row the one whose text stands for all that belong together: the same for all of them.</param>
    /// <param name="Likeness">For each row how alike its text is to that one.</param>
    sealed record Clusters(MRecord[] Rows, int[] First, int[] Standing, double[] Likeness)
    {
        public static Clusters Of(MTable table, int[] places, FuzzyOptions options, CancellationToken cancel)
        {
            MRecord[] rows = [.. table.Rows.Select(r => r.TakenOut)];
            // Texts that differ in case only, or in the order of their words, are different ones, each with its number of rows
            // (measured); null is the same as an empty text.
            var known = new Dictionary<string, int>(StringComparer.Ordinal);
            var (first, counts, textOf) = (new List<int>(), new List<int>(), new int[rows.Length]);
            for (var i = 0; i < rows.Length; i++)
            {
                var text = string.Join('\0', places.Select(p => rows[i][p].Value is MText part ? part.Text : ""));
                if (!known.TryGetValue(text, out textOf[i]))
                {
                    known.Add(text, textOf[i] = first.Count);
                    first.Add(i);
                    counts.Add(0);
                }
                counts[textOf[i]]++;
            }
            var together = new FuzzyTexts([.. first.Select(i => Words(rows[i], places, options.IgnoresCase))], options, cancel).Together(counts);
            return new Clusters(rows, [.. textOf.Select(t => first[t])], [.. textOf.Select(t => first[together[t].Standing])], [.. textOf.Select(t => together[t].Likeness)]);
        }
    }

    static MValue Clustered(Call call)
    {
        var table = call.Table(0);
        var places = Keys(table, [call.Text(1)]);
        var name = call.Text(2);
        var options = Read(call, 3, false);
        if (table.Columns.Contains(name))
            throw MException.Expression($"The table has a column \"{name}\" already.", MNull.Value);
        var type = table.Layout.Row.Fields[places[0]].Type;
        var layout = table.Layout.WithoutKeys().And(name, type);
        if (options.Name is { } likeness)
            layout = layout.And(likeness, MType.Number);
        return MTable.Stream(layout, () =>
        {
            var clusters = Clusters.Of(table, places, options, call.Engine.Cancellation);
            return clusters.Rows.Select((row, i) =>
            {
                // A null stays one; an empty text among more nulls would get null, which a column of texts does not have.
                var text = row[places[0]].Value is MNull own ? own : clusters.Rows[clusters.Standing[i]][places[0]].Value;
                if (text is MNull && row[places[0]].Value is not MNull)
                    throw MException.NotOfType(text, type.NonNullable);
                return new MRecord(layout.Columns, options.Name == null ? [.. row.Fields, text] : [.. row.Fields, text, MNumber.Of(FuzzyTexts.Shown(clusters.Likeness[i], true))]);
            });
        });
    }

    static MValue Grouped(Call call)
    {
        var table = call.Table(0);
        var names = TableTools.NamesOnce(call[1]);
        var places = Keys(table, names);
        var aggregates = TableGroups.Aggregate.Several(call.List(2));
        var options = Read(call, 3, false);
        var columns = MKeys.Of([.. names, .. aggregates.Select(a => a.Name)]);
        var layout = MTableType.Of(MRecordType.Exactly(columns, [.. places.Select(p => table.Layout.Row.Fields[p]), .. aggregates.Select(a => new MField(a.Type))], false));
        // First come the groups of several texts, then texts alone that several rows have, then those of one row, each sort in the
        // order in which they begin. In a group the rows of the text that stands for it come first, then those of each other text
        // in the order in which the texts begin (all measured). What the rows are of nothing says.
        var held = MTableType.OfAny(table.Columns);
        return MTable.Stream(layout, () =>
        {
            var clusters = Clusters.Of(table, places, options, call.Engine.Cancellation);
            return Enumerable.Range(0, clusters.Rows.Length).GroupBy(i => clusters.Standing[i]).OrderBy(g => g.Any(i => clusters.First[i] != g.Key) ? 0 : g.Count() > 1 ? 1 : 2).Select(g =>
            {
                var inner = MTable.Of(held, [.. g.OrderBy(i => clusters.First[i] == g.Key ? -1 : clusters.First[i]).Select(i => clusters.Rows[i])]);
                return new MRecord(columns, [.. places.Select(p => clusters.Rows[g.Key][p]), .. aggregates.Select(a => MDelayed.Of(() => a.Function.Invoke(inner)))]);
            });
        });
    }
}
