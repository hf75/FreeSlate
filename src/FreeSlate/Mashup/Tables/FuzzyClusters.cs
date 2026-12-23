namespace FreeSlate.Mashup;

/// <summary>Texts brought together because they are alike, and the one that stands for them.</summary>
/// <remarks>
/// <para>
/// Measured with some three thousand small tables and some of made texts (questions/m/tables-fuzzy.txt). The pairs that are
/// found are followed from the most alike on, of those as alike in the order of the table. A text that belongs to none yet goes
/// with the other. The text that stands for them stays, unless what comes has one that more rows have.
/// </para>
/// <para>
/// Two groups of several texts each come together only where the pair that joins them is no matter of their rare texts. Of the
/// ten that most rows have in each group those are taken that are like one of the ten of the other. Where all rows of these are
/// n, and each of the other texts of the ten has c rows, n ln n has to be at least three tenths of the sum of c ln c; so texts
/// that all stand there once always come together ("ab cd" and "gh ij" by "cd ef" and "ef gh"). In a group of two it has to be
/// the text that as many rows have as the other, or more.
/// </para>
/// </remarks>
sealed partial class FuzzyTexts
{
    /// <summary>How many texts of a group are looked at when it is to come together with another.</summary>
    const int Looked = 10;

    /// <summary>More pairs than this are not held.</summary>
    const int MostPairs = 1 << 25;

    sealed class Cluster(int text)
    {
        public List<int> Texts { get; } = [text];

        /// <summary>The texts most rows have, of those with as many the one that came earlier.</summary>
        public int[] First { get; set; } = [text];

        /// <summary>The text that stands for all.</summary>
        public int Standing { get; set; } = text;

        /// <summary>Another number whenever something has come.</summary>
        public int State { get; set; } = text;
    }

    /// <summary>Two entries that are like each other, the earlier one first.</summary>
    readonly record struct Pair(int One, int Other, float Likeness);

    /// <summary>For each text the one that stands for it, and how alike it is to that: the least on the best way there by pairs.</summary>
    /// <param name="counts">How many rows have each text.</param>
    public (int Standing, double Likeness)[] Together(IReadOnlyList<int> counts)
    {
        var clusters = new Cluster[entryOf.Length];
        for (var i = 0; i < clusters.Length; i++)
            clusters[i] = new Cluster(i);
        var states = clusters.Length;
        // Texts of the same words are as alike as can be.
        foreach (var entry in entries)
        {
            foreach (var text in entry.Rows.Skip(1))
                Join(clusters[entry.Rows[0]], clusters[text]);
        }
        var pairs = Pairs();
        var (apart, known) = (new HashSet<(int, int)>(), new Dictionary<(int, int), bool>());
        foreach (var (one, other, _) in pairs)
        {
            var (a, b) = (clusters[entries[one].Rows[0]], clusters[entries[other].Rows[0]]);
            if (a != b && (a.Texts.Count == 1 || b.Texts.Count == 1 || Fit(a, b)))
                Join(a, b);
        }
        return Ways(clusters, pairs);

        void Join(Cluster stays, Cluster comes)
        {
            // A single text comes to the others, wherever it stands.
            if (stays.Texts.Count == 1 && comes.Texts.Count > 1)
                (stays, comes) = (comes, stays);
            int[] first = [.. stays.First.Concat(comes.First).OrderByDescending(t => counts[t]).Take(Looked)];
            var standing = counts[comes.Standing] > counts[stays.Standing] ? comes.Standing : stays.Standing;
            // The shorter list is moved, else a long chain would take time by its square.
            var (kept, moved) = stays.Texts.Count >= comes.Texts.Count ? (stays, comes) : (comes, stays);
            foreach (var text in moved.Texts)
                clusters[text] = kept;
            kept.Texts.AddRange(moved.Texts);
            (kept.First, kept.Standing, kept.State) = (first, standing, states++);
        }

        // Two groups found not to fit stay apart as long as nothing has come to one of them.
        bool Fit(Cluster a, Cluster b)
        {
            var states = (Math.Min(a.State, b.State), Math.Max(a.State, b.State));
            if (apart.Contains(states))
                return false;
            cancel.ThrowIfCancellationRequested();
            var (isLinked, isOtherLinked) = (new bool[a.First.Length], new bool[b.First.Length]);
            for (var i = 0; i < a.First.Length; i++)
            {
                for (var j = 0; j < b.First.Length; j++)
                {
                    if (AreAlike(entryOf[a.First[i]], entryOf[b.First[j]]))
                        isLinked[i] = isOtherLinked[j] = true;
                }
            }
            if (Weighs(a, isLinked) && Weighs(b, isOtherLinked))
                return true;
            apart.Add(states);
            return false;
        }

        // Whether those of the first texts of a group that are like one of another's weigh enough among all of them.
        bool Weighs(Cluster cluster, bool[] isLinked)
        {
            var (linked, others) = (0L, new List<int>());
            for (var i = 0; i < isLinked.Length; i++)
            {
                if (isLinked[i])
                    linked += counts[cluster.First[i]];
                else
                    others.Add(counts[cluster.First[i]]);
            }
            return linked > 0 && (others.Count == 0 || (isLinked.Length == 2 ? linked >= others[0] : linked * Math.Log(linked) >= 0.3 * others.Sum(c => c * Math.Log(c)) - 1e-9));
        }

        // Every pair is looked at here, whatever words it would have to be found by, and all words that are alike.
        bool AreAlike(int one, int other)
        {
            var pair = (Math.Min(one, other), Math.Max(one, other));
            if (known.TryGetValue(pair, out var isAlike))
                return isAlike;
            if (known.Count >= 1 << 20)
                known.Clear();
            return known[pair] = (Likeness(Against(Taken(pair.Item1), pair.Item2), pair.Item2, false) ?? Likeness(Against(Taken(pair.Item2), pair.Item1), pair.Item1, false)) != null;
        }
    }

    /// <summary>A text with all of its words that are like one of an entry, also of those of which it has more than ten.</summary>
    Left Against(Left left, int entry)
    {
        var all = new Left(left.Words) { Weight = left.Weight, Found = left.Found };
        left.Weights.CopyTo(all.Weights, 0);
        foreach (var word in entries[entry].Words.Distinct())
        {
            var some = left.Wanted.TryGetValue(word, out var wanted) ? wanted.FindAll(w => w.Length > 1) : [];
            for (var i = 0; i < left.Words.Length; i++)
            {
                if (left.Words[i].Column == words[word].Column && FuzzyWords.Edits(left.Words[i].Text, words[word].Text) is { } edits)
                    some.Add((i, 1, FuzzyWords.Cost(left.Words[i].Text, words[word].Text, edits)));
            }
            if (some.Count > 0)
                all.Wanted.Add(word, some);
        }
        return all;
    }

    readonly Dictionary<int, Left> taken = [];

    /// <summary>An entry as a text that is looked for.</summary>
    Left Taken(int entry)
    {
        if (taken.TryGetValue(entry, out var left))
            return left;
        if (taken.Count >= 1 << 14)
            taken.Clear();
        return taken[entry] = Take(Array.ConvertAll(entries[entry].Words, w => words[w]));
    }

    /// <summary>
    /// All pairs that are found, the most alike first: as alike as the earlier text finds the later, or where it does not, the
    /// other way round ("abcefg" does not find "abce", which finds it).
    /// </summary>
    List<Pair> Pairs()
    {
        var pairs = new List<Pair>();
        var later = new int[entries.Count][];
        for (var i = 0; i < later.Length; i++)
        {
            cancel.ThrowIfCancellationRequested();
            var left = Taken(i);
            var found = new List<int>();
            foreach (var other in Candidates(left))
            {
                if (other == i || other < i && Array.BinarySearch(later[other], i) >= 0 || Likeness(left, other) is not { } likeness)
                    continue;
                if (other > i)
                    found.Add(other);
                if (pairs.Count >= MostPairs)
                    throw MException.NoMemory();
                pairs.Add(new(Math.Min(i, other), Math.Max(i, other), (float)likeness));
            }
            found.Sort();
            later[i] = [.. found];
        }
        pairs.Sort((a, b) => a.Likeness != b.Likeness ? b.Likeness.CompareTo(a.Likeness) : a.One != b.One ? a.One.CompareTo(b.One) : a.Other.CompareTo(b.Other));
        return pairs;
    }

    /// <summary>How alike each text is to the one that stands for it: by the least alike pair on the way there, where the way is chosen on which that is the most alike; it goes by texts of the same group only.</summary>
    (int Standing, double Likeness)[] Ways(Cluster[] clusters, List<Pair> pairs)
    {
        // These ways consist of the pairs that first bring two texts together when all are followed from the most alike on.
        var (top, next) = (new int[entries.Count], new List<(int Entry, double Likeness)>?[entries.Count]);
        for (var i = 0; i < top.Length; i++)
            top[i] = i;
        foreach (var (one, other, likeness) in pairs)
        {
            if (clusters[entries[one].Rows[0]] != clusters[entries[other].Rows[0]] || Top(one) == Top(other))
                continue;
            top[Top(other)] = Top(one);
            (next[one] ??= []).Add((other, likeness));
            (next[other] ??= []).Add((one, likeness));
        }
        var likenesses = new double[entries.Count];
        var open = new Stack<int>();
        foreach (var cluster in clusters.Distinct())
        {
            // A text without words belongs to no other.
            if (entryOf[cluster.Standing] < 0)
                continue;
            likenesses[entryOf[cluster.Standing]] = 1;
            open.Push(entryOf[cluster.Standing]);
            while (open.TryPop(out var entry))
            {
                foreach (var (other, likeness) in next[entry] ?? [])
                {
                    if (likenesses[other] > 0)
                        continue;
                    likenesses[other] = Math.Min(likenesses[entry], likeness);
                    open.Push(other);
                }
            }
        }
        return [.. clusters.Select((cluster, text) => (cluster.Standing, entryOf[text] < 0 ? 1 : likenesses[entryOf[text]]))];

        int Top(int entry)
        {
            while (top[entry] != entry)
                entry = top[entry] = top[top[entry]];
            return entry;
        }
    }
}
