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
sealed partial class FuzzyTexts
{
    /// <summary>One text on the right, however many rows have it.</summary>
    sealed class Entry(int[] words)
    {
        public int[] Words { get; } = words;
        public List<int> Rows { get; } = [];

        /// <summary>The words by which it is found.</summary>
        public int[] Leading { get; set; } = [];

        /// <summary>What all words count together.</summary>
        public double Weight { get; set; }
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
    /// <param name="options">What was asked for.</param>
    /// <param name="cancel">Ends the work.</param>
    public FuzzyTexts(IReadOnlyList<FuzzyWord[]> texts, FuzzyOptions options, CancellationToken cancel)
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
            for (var i = 0; i < entry.Words.Length; i++)
            {
                if (Array.IndexOf(entry.Words, entry.Words[i]) == i)
                    counts[entry.Words[i]]++;
            }
        }
        rows = texts.Count;
        marks = new int[entries.Count];
        longest = lengths.Count == 0 ? 0 : lengths.Keys.Max(k => k.Length);
        unknown = Weight(2);
        for (var i = 0; i < entries.Count; i++)
        {
            entries[i].Leading = Leading([.. entries[i].Words.Select(w => (WeightOf(w), w))]);
            foreach (var word in entries[i].Leading.Distinct())
                leading[word].Add(i);
            entries[i].Weight = entries[i].Words.Sum(WeightOf);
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
        var count = Lead(words);
        return [.. words.Take(count).Select(w => w.Word)];
    }

    /// <summary>Brings these words to the front, and tells how many they are.</summary>
    int Lead(List<(double Weight, int Word)> words)
    {
        if (words.Count > 1)
            words.Sort(static (a, b) => a.Word < 0 || b.Word < 0 ? (a.Word < 0 ? 0 : 1).CompareTo(b.Word < 0 ? 0 : 1) : a.Weight != b.Weight ? b.Weight.CompareTo(a.Weight) : a.Word.CompareTo(b.Word));
        double all = 0, before = 0;
        foreach (var (weight, _) in words)
            all += weight;
        // From 0.8 on so many that no pair is missed: of what both have together at least 2t - 1 is in both. Below as exact
        // numbers: at 0.3 a word before which 7 of 10 stand is not one of them, at 0.6 one before which 2 of 5 do is (measured).
        var over = options.Threshold < 0.8 ? 1 - options.Threshold : 2 * (1 - options.Threshold) + 1e-9;
        var count = 0;
        while (count < words.Count && (count == 0 || Math.FusedMultiplyAdd(over, all, -before) >= 0))
            before += words[count++].Weight;
        return count;
    }

    /// <summary>Whether an entry has one of the words by which a text is found that has these; changes their order.</summary>
    bool IsLed(List<(double Weight, int Word)> words, Entry entry)
    {
        var count = Lead(words);
        for (var i = 0; i < count; i++)
        {
            if (entry.Leading.Contains(words[i].Word))
                return true;
        }
        return false;
    }

    /// <summary>How many words beside itself one is taken for.</summary>
    const int MostAlike = 10;

    /// <summary>The words on the right that are like one, what each costs with it.</summary>
    /// <remarks>
    /// More than ten beside itself are not looked at, whatever the threshold: "texture" finds of "textura" to "texturz" itself,
    /// "textura" and those from "texturp" to "texturx". These are the first when all that are like it, in the order of their
    /// characters, are sorted by their edits as .NET sorts, which up to 16 leaves those of as many as they are and mixes more
    /// (measured with 26, 100 and 1000). Another first letter makes no difference here, only in what the word costs.
    /// </remarks>
    List<(int Word, double Cost)> Like(FuzzyWord word)
    {
        if (likes.TryGetValue(word, out var found))
            return found;
        cancel.ThrowIfCancellationRequested();
        var alike = new List<(int Word, int Edits)>();
        var self = ids.GetValueOrDefault(word, -1);
        var text = word.Text;
        var reach = FuzzyWords.Reach(text.Length);
        var signature = FuzzyWords.Signature(text);
        for (var length = Math.Max(1, text.Length - reach); length <= text.Length + reach; length++)
        {
            if (!lengths.TryGetValue((word.Column, length), out var some))
                continue;
            foreach (var id in some)
            {
                if (id != self && FuzzyWords.LeastEdits(signature, signatures[id]) <= reach && FuzzyWords.Edits(text, words[id].Text) is { } edits)
                    alike.Add((id, edits));
            }
        }
        if (alike.Count > 1)
        {
            alike.Sort((a, b) => string.CompareOrdinal(words[a.Word].Text, words[b.Word].Text));
            alike.Sort(static (a, b) => a.Edits.CompareTo(b.Edits));
        }
        found = [.. alike.Take(MostAlike).Select(a => (a.Word, FuzzyWords.Cost(text, words[a.Word].Text, a.Edits)))];
        if (self >= 0)
            found.Add((self, 0));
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
        public Dictionary<int, List<Link>> Found { get; init; } = [];

        /// <summary>What all words count together.</summary>
        public double Weight { get; set; }
    }

    // What is filled anew for each text or pair.
    readonly List<Link> links = [];
    readonly List<(double Weight, int Word)> written = [];
    readonly List<int> candidates = [];
    readonly int[] marks;
    int mark;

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
        left.Weight = left.Weights.Sum();
        return left;

        void Want(int word, int start, int length, double cost) => Of(left.Wanted, word).Add((start, length, cost));

        void Find(int entry, Link link) => Of(left.Found, entry).Add(link);
    }

    /// <summary>The entries that can be like a text: those found by a word it has, or by what is written otherwise.</summary>
    List<int> Candidates(Left left)
    {
        candidates.Clear();
        mark++;
        Add(left.Found.Keys);
        // Without words written otherwise it is known before which of the text's own words another must be found by.
        var isPlain = left.Found.Count == 0 && left.Wanted.All(w => w.Value.TrueForAll(p => p.Length == 1 && p.Cost == 0));
        var own = isPlain ? Leading([.. left.Known]) : null;
        foreach (var word in left.Wanted.Keys)
        {
            if (own == null || own.Contains(word))
                Add(leading[word]);
        }
        return candidates;

        void Add(IEnumerable<int> some)
        {
            foreach (var entry in some)
            {
                if (marks[entry] != mark)
                    candidates.Add(entry);
                marks[entry] = mark;
            }
        }
    }

    /// <summary>How alike a text and an entry are; null where they are less than the threshold asks for, or not looked at.</summary>
    /// <remarks>
    /// The words of the left take one after the other the first on the right that is like them and free, not the most like
    /// one: "abd" has 1.13 with "abc abd", 1 with "abd abc"; what is written together comes before ("apple s" and "apples" are
    /// 0.95). The other way round, for the share of the right that is on the left, each word on the right takes the most like
    /// one (all measured).
    /// </remarks>
    /// <param name="left">The text.</param>
    /// <param name="entry">The entry.</param>
    /// <param name="isLed">Whether they have to have one of the words in common by which a text is found.</param>
    double? Likeness(Left left, int entry, bool isLed = true)
    {
        var parts = entries[entry].Words;
        links.Clear();
        written.Clear();
        var isPlain = left.Words.Length <= 64;
        if (left.Found.Count > 0 && left.Found.TryGetValue(entry, out var found))
        {
            links.AddRange(found);
            isPlain = false;
        }
        ulong taken = 0;
        for (var place = 0; place < parts.Length; place++)
        {
            if (!left.Wanted.TryGetValue(parts[place], out var wanted))
                continue;
            foreach (var (start, length, cost) in wanted)
            {
                links.Add(new Link(start, length, place, 1, cost));
                isPlain &= wanted.Count == 1 && length == 1 && (taken & 1UL << start) == 0;
                taken |= 1UL << start;
            }
        }
        if (links.Count == 0)
            return null;
        if (isPlain && Plain(left, entries[entry], isLed) is var (isKnown, alike) && isKnown)
            return alike;
        Span<bool> isTaken = stackalloc bool[256], isFound = stackalloc bool[256];
        isTaken = left.Words.Length > 256 ? new bool[left.Words.Length] : isTaken[..left.Words.Length];
        isFound = parts.Length > 256 ? new bool[parts.Length] : isFound[..parts.Length];

        links.Sort((a, b) => a.Start != b.Start ? a.Start.CompareTo(b.Start) : a.Length + a.Width != b.Length + b.Width ? (b.Length + b.Width).CompareTo(a.Length + a.Width) : a.Place.CompareTo(b.Place));
        // The text as it would be with the words of the right: by the first of these it must be found.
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
        if (isLed && !IsLed(written, entries[entry]))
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
        return Mean(Math.Max(ofLeft, both / (both + costs + onlyRight)), ofAll);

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

    /// <summary>
    /// The same where each word stands for one of the other text at most, and none but one is written otherwise: then there is
    /// nothing to choose. Not known are those of which more are written otherwise.
    /// </summary>
    (bool IsKnown, double? Likeness) Plain(Left left, Entry right, bool isLed)
    {
        double both = 0, costs = 0, onlyLeft = left.Weight;
        ulong taken = 0;
        foreach (var link in links)
        {
            if (link.Cost > 0 && costs > 0)
            {
                written.Clear();
                return (false, null);
            }
            var weight = WeightOf(right.Words[link.Place]);
            both += weight;
            costs += weight * link.Cost;
            onlyLeft -= left.Weights[link.Start];
            taken |= 1UL << link.Start;
            written.Add((weight, right.Words[link.Place]));
        }
        var onlyRight = right.Weight - both;
        var (ofLeft, ofRight) = (both / (both + costs + onlyLeft), both / (both + costs + onlyRight));
        if (Mean(Math.Max(ofLeft, ofRight), both / (both + costs + onlyLeft + onlyRight)) is { } likeness)
        {
            for (var i = 0; i < left.Words.Length; i++)
            {
                if ((taken & 1UL << i) == 0)
                    written.Add(left.Known[i]);
            }
            if (!isLed || IsLed(written, right))
                return (true, likeness);
        }
        return (true, null);
    }

    /// <summary>
    /// The mean of two shares, if it is as much as is asked for. Written like this it is as with Excel for those that are just
    /// that alike: at 0.8 the pair with 0.6 of all is not found, at 0.7 that with 0.4 is (measured with nine shares).
    /// </summary>
    double? Mean(double share, double ofAll) => ofAll >= 2 * options.Threshold - share ? (share + ofAll) / 2 : null;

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

    /// <summary>What Excel shows of a likeness: two digits, the rest cut off.</summary>
    /// <param name="likeness">The likeness.</param>
    /// <param name="isTogether">Of texts brought together, which are kept with fewer digits: 0.9 is 0.89 there, 0.8 stays (measured).</param>
    public static double Shown(double likeness, bool isTogether) => isTogether ? Math.Floor((float)likeness * 100.0) / 100 : Math.Floor(likeness * 100 + 1e-9) / 100;
}
