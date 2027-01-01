using Of = FreeSlate.Xlsx.Filling.Weights.Of;

namespace FreeSlate.Xlsx.Filling;

/// <summary>
/// Finds the simplest rule that explains examples: each is a row of texts and the text typed for it. A rule puts constant texts, parts of
/// the row's texts and lists of their words together (see <see cref="FillRule"/>). The search goes along the texts of all examples at once: its
/// states are how far each of them has been explained, a step goes on by the same constant, the same part or the same list in all of them,
/// and the cheapest way to the ends is the rule (Dijkstra's algorithm).
/// </summary>
sealed class RuleSearch
{
    /// <summary>Texts longer than this are not explained letter by letter.</summary>
    const int LongestText = 254;

    /// <summary>So many examples are searched together; the others are held against what was found.</summary>
    const int Together = 7;

    /// <summary>The search ends after so much work: a column nothing explains must not take long.</summary>
    const int MostWork = 3_000_000;

    readonly Weights weights;
    readonly (SourceText[] Row, string Text)[] examples;
    readonly Dictionary<ulong, (double Cost, ulong From, Func<RuleStep>? Step)> reached = [];
    readonly PriorityQueue<ulong, double> open = new();
    readonly int[] at;
    int work;

    RuleSearch(Weights weights, (SourceText[] Row, string Text)[] examples)
    {
        (this.weights, this.examples) = (weights, examples);
        at = new int[examples.Length];
    }

    /// <summary>The simplest rule that gives each example's text for its row, or null where there is none.</summary>
    public static FillRule? Find(IReadOnlyList<(SourceText[] Row, string Text)> examples, Weights? weights = null)
    {
        weights ??= Weights.Fitted;
        if (examples.Count == 0 || examples.Any(e => e.Text.Length is 0 or > LongestText))
            return null;
        // A few examples are explained together; one of the others that the rule does not fit joins them.
        var some = examples.Take(Math.Min(3, examples.Count)).ToList();
        while (true)
        {
            var rule = new RuleSearch(weights, [.. some]).Search();
            if (rule == null)
                return null;
            var other = examples.FirstOrDefault(e => rule.Apply(e.Row) != e.Text);
            if (other.Row == null)
                return rule;
            if (some.Count >= Together || some.Contains(other))
                return null;
            some.Add(other);
        }
    }

    FillRule? Search()
    {
        var goal = 0ul;
        for (var i = 0; i < examples.Length; i++)
            goal |= (ulong)examples[i].Text.Length << 8 * i;
        reached[0] = (0, 0, null);
        open.Enqueue(0, 0);
        while (open.TryDequeue(out var state, out var cost))
        {
            if (cost > reached[state].Cost)
                continue;
            if (state == goal)
                return Rule(goal);
            if (work > MostWork)
                return null;
            for (var i = 0; i < at.Length; i++)
                at[i] = (int)(state >> 8 * i & 0xFF);
            GoOn(state, cost);
        }
        return null;
    }

    FillRule Rule(ulong goal)
    {
        var steps = new List<RuleStep>();
        for (var state = goal; state != 0; state = reached[state].From)
            steps.Add(reached[state].Step!());
        steps.Reverse();
        return new FillRule(steps, reached[goal].Cost);
    }

    /// <summary>Notes a way on: how long the texts are that a step explains in each example.</summary>
    void Reach(ulong state, double cost, ReadOnlySpan<int> lengths, Func<RuleStep> step)
    {
        var next = state;
        for (var i = 0; i < lengths.Length; i++)
            next += (ulong)lengths[i] << 8 * i;
        if (next == state || reached.TryGetValue(next, out var known) && known.Cost <= cost)
            return;
        reached[next] = (cost, state, step);
        open.Enqueue(next, cost);
    }

    bool Ends(int example, int length) => at[example] + length == examples[example].Text.Length;

    void GoOn(ulong state, double cost)
    {
        Constants(state, cost);
        for (var column = 0; column < examples[0].Row.Length; column++)
        {
            for (var letters = LetterCase.AsIs; letters <= LetterCase.Proper; letters++)
            {
                var texts = new string[examples.Length];
                for (var i = 0; i < texts.Length; i++)
                    texts[i] = LetterCases.Change(examples[i].Row[column].Text, letters);
                Parts(state, cost, column, letters, texts);
                Lists(state, cost, column, letters, texts);
            }
        }
    }

    void Constants(ulong state, double cost)
    {
        var first = examples[0].Text;
        var length = first.Length - at[0];
        for (var i = 1; i < examples.Length; i++)
            length = Math.Min(length, first.AsSpan(at[0]).CommonPrefixLength(examples[i].Text.AsSpan(at[i])));
        Span<int> lengths = stackalloc int[examples.Length];
        cost += weights[Of.Constant] + (state == 0 ? weights[Of.ConstantFirst] : 0);
        for (var n = 1; n <= length; n++)
        {
            // A letter or digit the row has, too, was hardly meant to stay the same, least of all a single letter one of its texts begins with; but one within a word
            // the row has nothing of says nothing ("Hello John!" for John Smith).
            var c = first[at[0] + n - 1];
            cost += weights[!char.IsLetterOrDigit(c) ? Of.ConstantSign
                : OfAnotherWord(at[0] + n - 1) ? Of.ConstantLetter
                : examples[0].Row.Any(s => s.Text.Contains(c)) ? IsInitial(at[0] + n - 1) ? Of.ConstantInitial : Of.ConstantSame
                : examples[0].Row.Any(s => s.Text.Contains(c, StringComparison.OrdinalIgnoreCase)) ? Of.ConstantCase : Of.ConstantLetter];
            lengths.Fill(n);
            var (text, all) = (first.Substring(at[0], n), Ends(0, n));
            Reach(state, cost + (all ? state == 0 ? weights[Of.AllConstant] : weights[Of.ConstantLast] : 0), lengths, () => new ConstantStep(text));
        }
    }

    /// <summary>Whether a letter of the first example stands in a word of which the row has nothing: no two letters of it that stand side by side there. A word that is all there is says nothing of that.</summary>
    bool OfAnotherWord(int place)
    {
        var text = examples[0].Text;
        var (from, to) = (place, place + 1);
        while (from > 0 && char.IsLetter(text[from - 1]))
            from--;
        while (to < text.Length && char.IsLetter(text[to]))
            to++;
        if (!char.IsLetter(text[place]) || to - from < 3 || to - from == text.Length)
            return false;
        for (var i = from; i < to - 1; i++)
        {
            var pair = text.AsSpan(i, 2);
            foreach (var source in examples[0].Row)
            {
                if (source.Text.AsSpan().Contains(pair, StringComparison.OrdinalIgnoreCase))
                    return false;
            }
        }
        return true;
    }

    /// <summary>Whether a letter of the first example stands alone, and a word of the row begins with it.</summary>
    bool IsInitial(int place)
    {
        var text = examples[0].Text;
        return char.IsLetter(text[place]) && (place == 0 || !char.IsLetterOrDigit(text[place - 1])) && (place == text.Length - 1 || !char.IsLetterOrDigit(text[place + 1]))
            && examples[0].Row.Any(s => Begins(s.Text, text[place]));

        static bool Begins(string text, char letter)
        {
            for (var i = text.IndexOf(letter); i >= 0; i = text.IndexOf(letter, i + 1))
            {
                if ((i == 0 || !char.IsLetterOrDigit(text[i - 1])) && i + 1 < text.Length && char.IsLetter(text[i + 1]))
                    return true;
            }
            return false;
        }
    }

    double Case(LetterCase letters) => letters switch
    {
        LetterCase.Capitals => weights[Of.CaseCapitals],
        LetterCase.Small => weights[Of.CaseSmall],
        LetterCase.Proper => weights[Of.CaseProper],
        _ => 0,
    };

    /// <summary>A way to name a place, with what it costs.</summary>
    readonly record struct Way(Place Place, double Cost);

    /// <summary>Ways to name a place of the first example's text that name the same places in the others' texts, too.</summary>
    sealed class Named(int[] places)
    {
        public readonly int[] Places = places;
        public readonly List<Way> Ways = [];
        public double Least = double.MaxValue;
    }

    readonly Dictionary<(int Column, int Place, bool End), List<Named>> named = [];

    List<Named> NamedAt(int column, int place, bool end)
    {
        if (named.TryGetValue((column, place, end), out var known))
            return known;
        var all = new List<Named>();
        foreach (var way in Place.At(examples[0].Row[column], place, end))
        {
            work++;
            var places = new int[examples.Length];
            places[0] = place;
            var fits = true;
            for (var i = 1; i < places.Length && fits; i++)
                fits = (places[i] = way.In(examples[i].Row[column])) >= 0;
            if (!fits)
                continue;
            var cost = weights.Cost(way, end);
            var one = all.Find(g => g.Places.AsSpan().SequenceEqual(places));
            if (one == null)
                all.Add(one = new Named(places));
            one.Ways.Add(new Way(way, cost));
            one.Least = Math.Min(one.Least, cost);
        }
        return named[(column, place, end)] = all;
    }

    /// <summary>What it costs at least to name a part: its two ends, less what is gained where both are named alike.</summary>
    double Least(Named from, Named to)
    {
        var least = from.Least + to.Least;
        foreach (var first in from.Ways)
        {
            if (first.Place.Kind is not (PlaceKind.RunStart or PlaceKind.After))
                continue;
            foreach (var last in to.Ways)
                least = Math.Min(least, first.Cost + last.Cost - weights.Gain(first.Place, last.Place));
        }
        return least;
    }

    void Parts(ulong state, double cost, int column, LetterCase letters, string[] texts)
    {
        var (source, wanted) = (texts[0], examples[0].Text);
        var lengths = new int[examples.Length];
        cost += weights[Of.Part] + Case(letters) + column * weights[Of.SecondColumn];
        for (var start = 0; start < source.Length; start++)
        {
            if (at[0] >= wanted.Length || source[start] != wanted[at[0]])
                continue;
            var most = source.AsSpan(start).CommonPrefixLength(wanted.AsSpan(at[0]));
            foreach (var from in NamedAt(column, start, false))
            {
                for (var n = 1; n <= most; n++)
                {
                    // A part that begins or ends with a blank or a sign hides what belongs to the text between.
                    var edges = Edge(source[start]) + (n > 1 ? Edge(source[start + n - 1]) : 0);
                    foreach (var to in NamedAt(column, start + n, true))
                    {
                        if (Fits(from.Places, to.Places))
                        {
                            var whole = start == 0 && n == source.Length && from.Least + to.Least == 0;
                            Reach(state, cost + (whole ? weights[Of.Whole] : Least(from, to) + edges), lengths, () => Part(column, letters, from, to));
                        }
                    }
                    // An end so many characters behind the beginning.
                    int[] ends = [.. from.Places.Select(p => p + n)];
                    if (Fits(from.Places, ends))
                        Reach(state, cost + from.Least + weights[Of.Ahead] + n * 0.001 + edges, lengths, () => Part(column, letters, from, new Named(ends)));
                }
            }
        }

        double Edge(char c) => char.IsLetterOrDigit(c) ? 0 : weights[char.IsWhiteSpace(c) ? Of.EdgeBlank : Of.EdgeSign];

        // Whether the part between places is what each example has next.
        bool Fits(int[] starts, int[] ends)
        {
            work++;
            for (var i = 0; i < lengths.Length; i++)
            {
                lengths[i] = ends[i] - starts[i];
                if (lengths[i] < 0 || ends[i] > texts[i].Length || at[i] + lengths[i] > examples[i].Text.Length
                    || !texts[i].AsSpan(starts[i], lengths[i]).SequenceEqual(examples[i].Text.AsSpan(at[i], lengths[i])))
                    return false;
            }
            return true;
        }
    }

    /// <summary>The part between places of the examples, with every way to name them, also as so many characters.</summary>
    PartStep Part(int column, LetterCase letters, Named from, Named to)
    {
        var ends = to.Ways.Count > 0 ? to : NamedAt(column, to.Places[0], true).Find(n => n.Places.AsSpan().SequenceEqual(to.Places)) ?? to;
        List<(Place Place, double Cost)> first = [.. from.Ways.Select(w => (w.Place, w.Cost))], last = [.. ends.Ways.Select(w => (w.Place, w.Cost))];
        var length = to.Places[0] - from.Places[0];
        if (Enumerable.Range(0, to.Places.Length).All(i => to.Places[i] - from.Places[i] == length))
            last.Add((new Place(PlaceKind.Ahead, length), weights[Of.Ahead] + length * 0.001));
        first.Sort((a, b) => a.Cost.CompareTo(b.Cost));
        last.Sort((a, b) => a.Cost.CompareTo(b.Cost));
        return new PartStep(column, letters, first, last, weights);
    }

    static readonly RunKind[] Listed = [RunKind.Letters, RunKind.Digits, RunKind.Capitals, RunKind.Word, RunKind.Capitalized];

    void Lists(ulong state, double cost, int column, LetterCase letters, string[] texts)
    {
        var lengths = new int[examples.Length];
        for (var k = 0; k < Listed.Length; k++)
        {
            var kind = Listed[k];
            // The example with the most runs says what stands behind each.
            var most = 0;
            for (var i = 1; i < examples.Length; i++)
            {
                if (examples[i].Row[column].Runs(kind).Length > examples[most].Row[column].Runs(kind).Length)
                    most = i;
            }
            var runs = examples[most].Row[column].Runs(kind);
            foreach (var butLast in (ReadOnlySpan<bool>)[false, true])
            {
                var count = runs.Length - (butLast ? 1 : 0);
                // Two at least, or it is a part.
                if (count < 2)
                    continue;
                foreach (var reversed in (ReadOnlySpan<bool>)[false, true])
                {
                    if (reversed && butLast)
                        continue;
                    var wanted = examples[most].Text.AsSpan(at[most]);
                    var (one, two) = (runs[reversed ? count - 1 : 0], runs[reversed ? count - 2 : 1]);
                    var head = texts[most].AsSpan(one.Start, one.End - one.Start);
                    var next = texts[most].AsSpan(two.Start, two.End - two.Start);
                    if (!wanted.StartsWith(head))
                        continue;
                    for (var signs = 0; signs <= 3 && head.Length + signs < wanted.Length; signs++)
                    {
                        work++;
                        if (!wanted[(head.Length + signs)..].StartsWith(next))
                            continue;
                        var behind = wanted.Slice(head.Length, signs).ToString();
                        var fits = true;
                        for (var i = 0; i < lengths.Length && fits; i++)
                            fits = (lengths[i] = Listing(i, column, texts[i], kind, behind, reversed, butLast)) >= 0;
                        if (fits)
                            Reach(state, cost + weights[Of.List] + k * weights[Of.ListKind] + Case(letters) + (reversed ? weights[Of.ListReversed] : 0) + (butLast ? weights[Of.ListButLast] : 0)
                                + signs * weights[Of.ListSign], lengths, () => new ListStep(column, letters, kind, behind, reversed, butLast));
                        break;
                    }
                }
            }
        }
    }

    /// <summary>How long the list of an example's runs is where it stands next in the example's text, or -1.</summary>
    int Listing(int example, int column, string text, RunKind kind, string behind, bool reversed, bool butLast)
    {
        var runs = examples[example].Row[column].Runs(kind);
        var count = runs.Length - (butLast ? 1 : 0);
        var wanted = examples[example].Text.AsSpan(at[example]);
        var length = 0;
        for (var i = 0; i < count; i++)
        {
            var (start, end) = runs[reversed ? count - 1 - i : i];
            if (!wanted[length..].StartsWith(text.AsSpan(start, end - start)) || !wanted[(length + end - start)..].StartsWith(behind))
                return -1;
            length += end - start + behind.Length;
        }
        return runs.Length > 0 ? length : -1;
    }
}
