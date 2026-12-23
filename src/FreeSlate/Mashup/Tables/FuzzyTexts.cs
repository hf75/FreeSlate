namespace FreeSlate.Mashup;

/// <summary>What the options of the functions say that match texts by likeness.</summary>
sealed record FuzzyOptions
{
    public double Threshold { get; init; } = 0.8;
    public bool IgnoresCase { get; init; } = true;

    /// <summary>Whether words that are written together are found though they stand apart on the other side.</summary>
    public bool IgnoresSpace { get; init; } = true;

    /// <summary>How many of the best a row on the left gets.</summary>
    public int Most { get; init; } = int.MaxValue;

    /// <summary>The name of the column that tells how alike they are.</summary>
    public string? Name { get; init; }

    /// <summary>Words, or several, that stand for others.</summary>
    public IReadOnlyList<(string[] From, string[] To)> Phrases { get; init; } = [];
}

/// <summary>A word of a row that is matched, and which of the columns it is in: a word is like none in another column.</summary>
readonly record struct FuzzyWord(string Text, int Column);

/// <summary>
/// Texts among which those are found that are like another: the right side of a fuzzy join, or all of a column whose texts are
/// to be brought together.
/// </summary>
/// <remarks>
/// <para>
/// Measured (questions/m/tables-fuzzy.txt), Excel gives a pair the mean of two shares: of the words of one text that are in
/// the other, and of all words of both that are in both. "red" is (1 + 1/2) / 2 like "red apple", and the other way round.
/// What a word costs that is written otherwise is added to its weight: "jon" is (1 / 1.0946 + 1 / 2.0946) / 2 like "john smith".
/// </para>
/// <para>
/// A word counts the more the fewer rows have it: the logarithm of their share, rounded, at least 1. A word that no row has
/// counts as if two had it.
/// </para>
/// <para>
/// Below 0.8 not every pair is looked at. The words of a text are taken by what they count, those the right does not have
/// before all, and of these only the first: those before which stands no more than the threshold leaves over (at 0.6 up to 0.4
/// of all). Two texts that have none of these in common are not alike: at 0.6 "engine bridge forest" does not find "bridge"
/// where all three count the same, though they are 0.67. That is so for each of more than 900 pairs among made texts. From
/// 0.8 on Excel looks for them in another way, by which it misses some, as it seems by chance (at 0.8 about one of ten of those
/// that are 0.83); here all are found.
/// </para>
/// </remarks>
sealed class FuzzyTexts
{
    /// <summary>One text on the right, however many rows have it.</summary>
    sealed class Entry(int[] words)
    {
        public int[] Words { get; } = words;
        public List<int> Rows { get; } = [];

        /// <summary>The words by which it is found.</summary>
        public int[] Leading { get; set; } = [];
    }

    /// <summary>Words on the left that stand for words on the right.</summary>
    /// <param name="Weight">What they count together, where that is not what those on the right do.</param>
    readonly record struct Link(int Start, int Length, int Place, int Width, double Cost, double? Weight = null);

    readonly FuzzyOptions options;
    readonly CancellationToken cancel;
    readonly int rows;
    readonly Dictionary<FuzzyWord, int> ids = [];
    readonly List<FuzzyWord> words = [];
    readonly List<ulong> signatures = [];
    readonly List<Entry> entries = [];

    /// <summary>For each row its entry; -1 for one without words.</summary>
    readonly int[] entryOf;

    /// <summary>For each word the entries that are found by it, and how many rows have it.</summary>
    readonly List<List<int>> leading = [];
    readonly List<int> counts = [];

    /// <summary>The words of a column by their lengths, and the longest of all.</summary>
    readonly Dictionary<(int Column, int Length), List<int>> lengths = [];
    readonly int longest;

    /// <summary>Two words that follow each other, written as one: where they stand.</summary>
    readonly Dictionary<FuzzyWord, List<(int Entry, int Place)>> pairs = [];

    /// <summary>For each phrase and what stands for it where they stand on the right, and which of both says what they count.</summary>
    readonly List<(string[] Left, string[] Right, string[] Counting, List<(int Entry, int Place)> Places)> phrases = [];

    readonly Dictionary<FuzzyWord, List<(int Word, double Cost)>> likes = [];
    readonly double unknown;

    /// <param name="texts">The words of each row; none for one that is like no other.</param>
    /// <param name="isOnce">Whether rows of the same words count as one for how much a word counts, as where they are brought together.</param>
    /// <param name="options">What was asked for.</param>
    /// <param name="cancel">Ends the work.</param>
    public FuzzyTexts(IReadOnlyList<FuzzyWord[]> texts, bool isOnce, FuzzyOptions options, CancellationToken cancel)
    {
        (this.options, this.cancel) = (options, cancel);
        entryOf = new int[texts.Count];
        var known = new Dictionary<FuzzyWord[], int>(new SameWords());
        for (var row = 0; row < texts.Count; row++)
        {
            entryOf[row] = -1;
            if (texts[row].Length == 0)
                continue;
            if (!known.TryGetValue(texts[row], out var place))
            {
                known.Add(texts[row], place = entries.Count);
                entries.Add(new Entry(Array.ConvertAll(texts[row], Id)));
            }
            entryOf[row] = place;
            var entry = entries[place];
            entry.Rows.Add(row);
            for (var i = 0; i < entry.Words.Length && !(isOnce && entry.Rows.Count > 1); i++)
            {
                if (Array.IndexOf(entry.Words, entry.Words[i]) == i)
                    counts[entry.Words[i]]++;
            }
        }
        rows = isOnce ? entries.Count : texts.Count;
        longest = lengths.Count == 0 ? 0 : lengths.Keys.Max(k => k.Length);
        unknown = Weight(2);
        for (var i = 0; i < entries.Count; i++)
        {
            entries[i].Leading = Leading([.. entries[i].Words.Select(w => (WeightOf(w), w))]);
            foreach (var word in entries[i].Leading.Distinct())
                leading[word].Add(i);
        }
        for (var i = 0; options.IgnoresSpace && i < entries.Count; i++)
        {
            var parts = entries[i].Words;
            for (var place = 0; place + 1 < parts.Length; place++)
            {
                var (one, next) = (words[parts[place]], words[parts[place + 1]]);
                if (one.Column == next.Column && FuzzyWords.IsJoined(one.Text) && FuzzyWords.IsJoined(next.Text))
                    Of(pairs, one with { Text = one.Text + next.Text }).Add((i, place));
            }
        }
        foreach (var (from, to) in options.Phrases)
        {
            phrases.Add((from, to, to, Places(to)));
            phrases.Add((to, from, to, Places(from)));
        }

        int Id(FuzzyWord word)
        {
            if (!ids.TryGetValue(word, out var id))
            {
                ids.Add(word, id = words.Count);
                words.Add(word);
                signatures.Add(FuzzyWords.Signature(word.Text));
                leading.Add([]);
                counts.Add(0);
                Of(lengths, (word.Column, word.Text.Length)).Add(id);
            }
            return id;
        }
    }

    sealed class SameWords : IEqualityComparer<FuzzyWord[]>
    {
        public bool Equals(FuzzyWord[]? a, FuzzyWord[]? b) => a.AsSpan().SequenceEqual(b);

        public int GetHashCode(FuzzyWord[] words)
        {
            var hash = new HashCode();
            foreach (var word in words)
                hash.Add(word);
            return hash.ToHashCode();
        }
    }

    static List<T> Of<TKey, T>(Dictionary<TKey, List<T>> lists, TKey key) where TKey : notnull
    {
        if (!lists.TryGetValue(key, out var list))
            lists.Add(key, list = []);
        return list;
    }

    /// <summary>Whether a phrase stands somewhere, all of it in one column.</summary>
    static bool Stands(ReadOnlySpan<FuzzyWord> text, string[] phrase)
    {
        if (text.Length < phrase.Length)
            return false;
        for (var i = 0; i < phrase.Length; i++)
        {
            if (text[i].Text != phrase[i] || text[i].Column != text[0].Column)
                return false;
        }
        return true;
    }

    /// <summary>Where a phrase stands on the right.</summary>
    List<(int Entry, int Place)> Places(string[] phrase)
    {
        var places = new List<(int, int)>();
        for (var entry = 0; phrase.Length > 0 && entry < entries.Count; entry++)
        {
            var parts = Array.ConvertAll(entries[entry].Words, w => words[w]);
            for (var place = 0; place < parts.Length; place++)
            {
                if (Stands(parts.AsSpan(place), phrase))
                    places.Add((entry, place));
            }
        }
        return places;
    }

    /// <summary>What a word counts that some rows have.</summary>
    double Weight(int having) => Math.Max(1, Math.Round(Math.Log((double)rows / having), MidpointRounding.AwayFromZero));

    double WeightOf(int word) => Weight(counts[word]);

    double WeightOf(FuzzyWord word) => ids.TryGetValue(word, out var id) ? WeightOf(id) : unknown;

    /// <summary>
    /// The words by which a text is found: those that count the most come first, of those that count the same the one that
    /// stands first on the right, and before all what does not stand there (-1).
    /// </summary>
    int[] Leading(List<(double Weight, int Word)> words)
    {
        words.Sort((a, b) => a.Word < 0 || b.Word < 0 ? (a.Word < 0 ? 0 : 1).CompareTo(b.Word < 0 ? 0 : 1) : a.Weight != b.Weight ? b.Weight.CompareTo(a.Weight) : a.Word.CompareTo(b.Word));
        double all = words.Sum(w => w.Weight), before = 0;
        // From 0.8 on so many that no pair is missed: of what both have together at least 2t - 1 is in both. Below as exact
        // numbers: at 0.3 a word before which 7 of 10 stand is not one of them, at 0.6 one before which 2 of 5 do is (measured).
        var over = options.Threshold < 0.8 ? 1 - options.Threshold : 2 * (1 - options.Threshold) + 1e-9;
        var count = 0;
        while (count < words.Count && (count == 0 || Math.FusedMultiplyAdd(over, all, -before) >= 0))
            before += words[count++].Weight;
        return [.. words.Take(count).Select(w => w.Word)];
    }

    /// <summary>The words on the right that are like one, what each costs with it.</summary>
    List<(int Word, double Cost)> Like(FuzzyWord word)
    {
        if (likes.TryGetValue(word, out var found))
            return found;
        cancel.ThrowIfCancellationRequested();
        found = [];
        var text = word.Text;
        var reach = FuzzyWords.Reach(text.Length);
        var signature = FuzzyWords.Signature(text);
        for (var length = Math.Max(1, text.Length - reach); length <= text.Length + reach; length++)
        {
            if (!lengths.TryGetValue((word.Column, length), out var some))
                continue;
            foreach (var id in some)
            {
                if (FuzzyWords.LeastEdits(signature, signatures[id]) <= reach && FuzzyWords.Cost(text, words[id].Text) is var cost && cost < 1)
                    found.Add((id, cost));
            }
        }
        likes.Add(word, found);
        return found;
    }

    /// <summary>A text on the left, with what of the right it can have to do with.</summary>
    sealed class Left(FuzzyWord[] words)
    {
        public FuzzyWord[] Words { get; } = words;
        public double[] Weights { get; } = new double[words.Length];

        /// <summary>
        /// The words of the text as they stand among those of the right, with what they count; -1 is one that is not there.
        /// Below 0.8 it is taken for one it is like, for that which counts the least (measured).
        /// </summary>
        public (double Weight, int Word)[] Known { get; } = new (double, int)[words.Length];

        /// <summary>For a word on the right what of the text stands for it.</summary>
        public Dictionary<int, List<(int Start, int Length, double Cost)>> Wanted { get; } = [];

        /// <summary>What was found at a place of an entry, not by a word alone.</summary>
        public Dictionary<int, List<Link>> Found { get; } = [];
    }

    Left Take(FuzzyWord[] text)
    {
        var left = new Left(text);
        for (var i = 0; i < text.Length; i++)
        {
            left.Weights[i] = WeightOf(text[i]);
            left.Known[i] = (left.Weights[i], ids.GetValueOrDefault(text[i], -1));
            foreach (var (word, cost) in Like(text[i]))
            {
                Want(word, i, 1, cost);
                if (options.Threshold < 0.8 && !ids.ContainsKey(text[i]) && (left.Known[i].Word < 0 || (WeightOf(word), -word).CompareTo((left.Known[i].Weight, -left.Known[i].Word)) < 0))
                    left.Known[i] = (WeightOf(word), word);
            }
            if (!options.IgnoresSpace || !FuzzyWords.IsJoined(text[i].Text))
                continue;
            if (pairs.TryGetValue(text[i], out var places))
            {
                foreach (var (entry, place) in places)
                    Find(entry, new Link(i, 1, place, 2, FuzzyWords.Joined));
            }
            var joined = text[i];
            for (var end = i + 1; end < text.Length && text[end].Column == joined.Column && FuzzyWords.IsJoined(text[end].Text) && joined.Text.Length + text[end].Text.Length <= longest; end++)
            {
                joined = joined with { Text = joined.Text + text[end].Text };
                if (ids.TryGetValue(joined, out var whole))
                    Want(whole, i, end + 1 - i, FuzzyWords.Joined);
            }
        }
        foreach (var (from, to, counting, places) in phrases)
        {
            for (var start = 0; places.Count > 0 && start < text.Length; start++)
            {
                if (!Stands(text.AsSpan(start), from))
                    continue;
                foreach (var (entry, place) in places)
                {
                    if (words[entries[entry].Words[place]].Column == text[start].Column)
                        Find(entry, new Link(start, from.Length, place, to.Length, FuzzyWords.Joined, counting.Sum(w => WeightOf(new FuzzyWord(w, text[start].Column)))));
                }
            }
        }
        return left;

        void Want(int word, int start, int length, double cost) => Of(left.Wanted, word).Add((start, length, cost));

        void Find(int entry, Link link) => Of(left.Found, entry).Add(link);
    }

    /// <summary>The entries that can be like a text: those found by a word it has, or by what is written otherwise.</summary>
    IEnumerable<int> Candidates(Left left)
    {
        var candidates = new HashSet<int>(left.Found.Keys);
        // Without words written otherwise it is known before which of the text's own words another must be found by.
        var isPlain = left.Found.Count == 0 && left.Wanted.All(w => w.Value.TrueForAll(p => p.Length == 1 && p.Cost == 0));
        var own = isPlain ? Leading([.. left.Known]) : null;
        foreach (var word in left.Wanted.Keys)
        {
            if (own == null || own.Contains(word))
                candidates.UnionWith(leading[word]);
        }
        return candidates;
    }

    /// <summary>How alike a text and an entry are; null where they are less than the threshold asks for, or not looked at.</summary>
    /// <remarks>
    /// The words of the left take one after the other the first on the right that is like them and free, not the most like
    /// one: "abd" has 1.13 with "abc abd", 1 with "abd abc"; what is written together comes before ("apple s" and "apples" are
    /// 0.95). The other way round, for the share of the right that is on the left, each word on the right takes the most like
    /// one (all measured).
    /// </remarks>
    double? Likeness(Left left, int entry)
    {
        var parts = entries[entry].Words;
        var links = left.Found.TryGetValue(entry, out var found) ? new List<Link>(found) : [];
        for (var place = 0; place < parts.Length; place++)
        {
            if (left.Wanted.TryGetValue(parts[place], out var wanted))
            {
                foreach (var (start, length, cost) in wanted)
                    links.Add(new Link(start, length, place, 1, cost));
            }
        }
        if (links.Count == 0)
            return null;
        Span<bool> isTaken = stackalloc bool[256], isFound = stackalloc bool[256];
        isTaken = left.Words.Length > 256 ? new bool[left.Words.Length] : isTaken[..left.Words.Length];
        isFound = parts.Length > 256 ? new bool[parts.Length] : isFound[..parts.Length];

        links.Sort((a, b) => a.Start != b.Start ? a.Start.CompareTo(b.Start) : a.Length + a.Width != b.Length + b.Width ? (b.Length + b.Width).CompareTo(a.Length + a.Width) : a.Place.CompareTo(b.Place));
        // The text as it would be with the words of the right: by the first of these it must be found.
        var written = new List<(double Weight, int Word)>();
        var (both, costs) = Matched(links, isTaken, isFound, written);
        double onlyLeft = 0, onlyRight = 0;
        for (var i = 0; i < left.Words.Length; i++)
        {
            if (isTaken[i])
                continue;
            onlyLeft += left.Weights[i];
            written.Add(left.Known[i]);
        }
        for (var i = 0; i < parts.Length; i++)
        {
            if (!isFound[i])
                onlyRight += WeightOf(parts[i]);
        }
        if (!Leading(written).Intersect(entries[entry].Leading).Any())
            return null;
        var (ofLeft, ofAll) = (both / (both + costs + onlyLeft), both / (both + costs + onlyLeft + onlyRight));

        links.Sort((a, b) => a.Place != b.Place ? a.Place.CompareTo(b.Place) : a.Cost != b.Cost ? a.Cost.CompareTo(b.Cost) : a.Start.CompareTo(b.Start));
        isTaken.Clear();
        isFound.Clear();
        (both, costs) = Matched(links, isTaken, isFound, null);
        onlyRight = 0;
        for (var i = 0; i < parts.Length; i++)
        {
            if (!isFound[i])
                onlyRight += WeightOf(parts[i]);
        }
        var share = Math.Max(ofLeft, both / (both + costs + onlyRight));
        // Written like this it is as with Excel for those that are as alike as is asked for: at 0.8 the pair with 0.6 of all is
        // not found, at 0.7 that with 0.4 is (measured with nine shares).
        return ofAll >= 2 * options.Threshold - share ? (share + ofAll) / 2 : null;

        // What is matched counts as the words on the right do.
        (double Both, double Costs) Matched(List<Link> links, Span<bool> isTaken, Span<bool> isFound, List<(double, int)>? written)
        {
            double both = 0, costs = 0;
            foreach (var (start, length, place, width, cost, counted) in links)
            {
                if (isTaken.Slice(start, length).Contains(true) || isFound.Slice(place, width).Contains(true))
                    continue;
                isTaken.Slice(start, length).Fill(true);
                isFound.Slice(place, width).Fill(true);
                double weight = 0;
                for (var i = place; i < place + width; i++)
                {
                    weight += WeightOf(parts[i]);
                    written?.Add((WeightOf(parts[i]), parts[i]));
                }
                weight = counted ?? weight;
                both += weight;
                costs += weight * cost;
            }
            return (both, costs);
        }
    }

    /// <summary>The rows on the right that are like a text, the most alike first, those alike in the order of the table.</summary>
    public List<(int Row, double Likeness)> Like(FuzzyWord[] text)
    {
        var made = new List<(int Row, double Likeness)>();
        if (text.Length == 0 || options.Most == 0)
            return made;
        var left = Take(text);
        foreach (var entry in Candidates(left))
        {
            if (Likeness(left, entry) is { } likeness)
                made.AddRange(entries[entry].Rows.Select(row => (row, Math.Round(likeness, 12))));
        }
        made.Sort((a, b) => a.Likeness != b.Likeness ? b.Likeness.CompareTo(a.Likeness) : a.Row.CompareTo(b.Row));
        if (made.Count > options.Most)
            made.RemoveRange(options.Most, made.Count - options.Most);
        return made;
    }

    /// <summary>
    /// The rows brought together: for each a number that all have that belong to it. Two belong together where the later one is
    /// like the earlier, looked at from this, or else from the later one ("abce" stands for "abcefg", though it is less like
    /// this than the other way round), and so do all that hang together by such pairs, though the ends of the chain be not alike.
    /// </summary>
    /// <param name="alike">How alike the pairs are that hold them together, by the first rows of both texts.</param>
    public int[] Clusters(out Dictionary<int, List<(int Row, double Likeness)>> alike)
    {
        alike = [];
        var seen = new HashSet<(int, int)>();
        var first = Enumerable.Range(0, entries.Count).ToArray();
        for (var i = 0; i < entries.Count; i++)
        {
            cancel.ThrowIfCancellationRequested();
            var left = Take(Array.ConvertAll(entries[i].Words, w => words[w]));
            foreach (var other in Candidates(left))
            {
                // What the earlier one found already counts as it was seen from there.
                if (other == i || other < i && seen.Contains((other, i)) || Likeness(left, other) is not { } likeness)
                    continue;
                seen.Add((i, other));
                first[Math.Max(Top(i), Top(other))] = Math.Min(Top(i), Top(other));
                Of(alike, entries[i].Rows[0]).Add((entries[other].Rows[0], likeness));
                Of(alike, entries[other].Rows[0]).Add((entries[i].Rows[0], likeness));
            }
        }
        return [.. entryOf.Select((entry, row) => entry < 0 ? row : entries[Top(entry)].Rows[0])];

        int Top(int entry)
        {
            while (first[entry] != entry)
                entry = first[entry] = first[first[entry]];
            return entry;
        }
    }

    /// <summary>Whether a row has a word at all.</summary>
    public bool HasWords(int row) => entryOf[row] >= 0;

    /// <summary>The first row with the same words as one.</summary>
    public int FirstOf(int row) => entryOf[row] < 0 ? row : entries[entryOf[row]].Rows[0];

    /// <summary>What Excel shows of a likeness: two digits, the rest cut off.</summary>
    /// <param name="likeness">The likeness.</param>
    /// <param name="isTogether">Of texts brought together, which are kept with fewer digits: 0.9 is 0.89 there, 0.8 stays (measured).</param>
    public static double Shown(double likeness, bool isTogether) => isTogether ? Math.Floor((float)likeness * 100.0) / 100 : Math.Floor(likeness * 100 + 1e-9) / 100;
}
