using System.Text;
using Change = FreeSlate.Pdf.TextDifference.Change;

namespace FreeSlate.Pdf;

/// <summary>Finds what differs between two versions of a document. The text is compared as one that goes on from page to page, so that
/// nothing differs only because a page ends somewhere else.</summary>
sealed partial class Comparing
{
    readonly PdfComparisonOptions options;
    readonly CancellationToken token;
    readonly List<ComparedSheet> before, after;
    readonly List<(ComparedSheet? Before,ComparedSheet? After)> pairs = [];
    readonly List<(PdfDifference Difference,(int Sheet,int Item,int At) Place)> found = [];

    internal IReadOnlyList<PdfPagePair> Pages { get; }
    internal IReadOnlyList<PdfDifference> Differences { get; }

    internal Comparing(PdfDocument before,PdfDocument after,PdfComparisonOptions options,CancellationToken token)
    {
        if ((options.Content & ~PdfComparedContent.All) != 0) throw new ArgumentException("Unknown content to compare.",nameof(options));
        (this.options,this.token) = (options,token);
        (this.before,this.after) = Read(before,after);
        FindRunning(this.before);
        FindRunning(this.after);
        PairSheets();
        MatchText();
        FindWhole();
        if (Wants(PdfComparedContent.Text) || Wants(PdfComparedContent.Formatting)) CompareText();
        if (Wants(PdfComparedContent.Pages)) ComparePages();
        if (Wants(PdfComparedContent.Pictures)) ComparePictures();
        if (Wants(PdfComparedContent.Drawings)) CompareDrawings();
        if (Wants(PdfComparedContent.Links)) CompareLinks(before,after);
        if (Wants(PdfComparedContent.Comments)) CompareComments(before,after);
        if (Wants(PdfComparedContent.Fields)) CompareFields(before,after);
        Differences = found.OrderBy(f => f.Place).Select(f => f.Difference).ToArray();
        Pages = pairs.Select(p => new PdfPagePair(p.Before?.Number,p.After?.Number)
        {
            Moved = p.Before?.Moved == true, Changed = p.Before?.Changed != false || p.After?.Changed != false
        }).ToArray();
    }

    bool Wants(PdfComparedContent content) => (options.Content & content) != 0;

    (List<ComparedSheet>,List<ComparedSheet>) Read(PdfDocument before,PdfDocument after)
    {
        if (before == after || OperatingSystem.IsBrowser()) return (Read(before,options.PagesBefore,token),Read(after,options.PagesAfter,token));
        // Two documents have nothing in common, so both can be read at the same time.
        using var both = CancellationTokenSource.CreateLinkedTokenSource(token);
        var second = Task.Run(() => Read(after,options.PagesAfter,both.Token),CancellationToken.None);
        try
        {
            var first = Read(before,options.PagesBefore,both.Token);
            return (first,second.GetAwaiter().GetResult());
        }
        catch
        {
            both.Cancel();
            ((IAsyncResult)second).AsyncWaitHandle.WaitOne();
            throw;
        }
    }

    List<ComparedSheet> Read(PdfDocument document,IReadOnlyList<int> pages,CancellationToken token)
    {
        document.CheckExtraction();
        if (pages.Any(p => p < 1 || p > document.PageCount)) throw new ArgumentOutOfRangeException(nameof(options),"The document does not have this page.");
        if (pages.Distinct().Count() != pages.Count) throw new ArgumentException("A page is named twice.",nameof(options));
        var pictures = new Dictionary<Dict,string>(ReferenceEqualityComparer.Instance);
        return [.. (pages.Count == 0 ? Enumerable.Range(1,document.PageCount) : pages).Select(p => document.ReadForComparison(p,options,pictures,token))];
    }

    // What stands at the same place on several pages and says the same, apart from numbers, is a header or a footer.
    internal static void FindRunning(List<ComparedSheet> sheets)
    {
        var groups = new Dictionary<string,List<(ComparedBlock Block,int Page)>>(StringComparer.Ordinal);
        for (int i = 0; i < sheets.Count; i++)
            foreach (var block in sheets[i].Blocks)
            {
                if (block.Words.Count == 0 || !block.Running && !Edge(block,.3)) continue;
                block.Part();
                string key = Masked(block);
                if (!groups.TryGetValue(key,out var list)) groups[key] = list = [];
                list.Add((block,i));
            }
        // What stands below each other in the middle of a page as well is a column of a table, which goes on up to the edge.
        ILookup<string,ComparedBlock>?[] inner = new ILookup<string,ComparedBlock>?[sheets.Count];
        foreach (var (key,list) in groups.Where(g => g.Key.Trim('#',' ').Length != 0 && !g.Value.Exists(b => b.Block.Running)).ToArray())
            if (list.Exists(b => (inner[b.Page] ??= sheets[b.Page].Blocks.Where(o => o.Words.Count != 0 && !Edge(o)).ToLookup(Masked,StringComparer.Ordinal))[key]
                .Count(o => Math.Abs(o.Box.X-b.Block.Box.X) < 1 || Math.Abs(o.Box.R-b.Block.Box.R) < 1) > 2)) groups.Remove(key);
        // How many of the pages around have it as well.
        var known = new Dictionary<ComparedBlock,int>(ReferenceEqualityComparer.Instance);
        foreach (var group in groups.Values)
            for (int i = 0; i < group.Count; i++)
            {
                var (block,page) = group[i];
                var pages = new HashSet<int> { page };
                for (int k = i-1; k >= 0 && page-group[k].Page <= 4; k--)
                    if (Level(group[k].Block,block)) pages.Add(group[k].Page);
                for (int k = i+1; k < group.Count && group[k].Page-page <= 4; k++)
                    if (Level(group[k].Block,block)) pages.Add(group[k].Page);
                if (pages.Count >= 3 || pages.Count == 2 && sheets.Count <= 4) known[block] = pages.Count;
            }
        foreach (var sheet in sheets)
            foreach (bool counted in new[] { false,true })
                foreach (bool top in new[] { true,false })
                {
                    // From the edge of the page inwards. What has other text between it and the edge hardly is a header, unless nearly all pages have it.
                    double first = top ? double.MaxValue : double.MinValue;
                    foreach (var block in sheet.Blocks.Where(b => b.Words.Count != 0 && Edge(b) && b.Box.Y < sheet.Height/2 == top).OrderBy(b => top ? b.Box.Y : -b.Box.T))
                    {
                        bool inside = top ? block.Box.Y > first-1 : block.Box.T < first+1;
                        // A number alone can stand in a table as well, but not in a line of its own or beside other parts of a header.
                        if (Counted(block) == counted && known.TryGetValue(block,out int same) && (!inside || same > 4) &&
                            !(counted && sheet.Blocks.Exists(o => o != block && !o.Running && Math.Abs(o.Box.Y-block.Box.Y) < 4))) block.Running = true;
                        if (!block.Running && (counted || !Counted(block))) first = top ? Math.Min(first,block.Box.T) : Math.Max(first,block.Box.Y);
                    }
                }
        // One with many lines goes on farther from the edge than others do. A row of a table that is the same on each page has something beside it.
        foreach (var sheet in sheets)
            foreach (bool top in new[] { true,false })
            {
                var own = sheet.Blocks.Where(b => b.Words.Count != 0 && b.Box.Y < sheet.Height/2 == top).ToArray();
                if (!Array.Exists(own,b => b.Running)) continue;
                double end = top ? own.Where(b => b.Running).Max(b => b.Box.T) : own.Where(b => b.Running).Min(b => b.Box.Y);
                foreach (var block in own.Where(b => !b.Running).OrderBy(b => top ? b.Box.Y : -b.Box.T))
                {
                    if (!known.TryGetValue(block,out int same) || same < 3 || Counted(block) || (top ? block.Box.Y-end : end-block.Box.T) > (block.Words[0].Format?.Size ?? 0) ||
                        sheet.Blocks.Exists(o => o != block && !o.Running && o.Words.Count != 0 && o.Box.Y < block.Box.T-1 && o.Box.T > block.Box.Y+1)) break;
                    block.Running = true;
                    end = top ? Math.Max(end,block.Box.T) : Math.Min(end,block.Box.Y);
                }
            }
        foreach (var group in groups.Values)
        {
            var series = group.Select(b => b.Block).Where(b => b.Running).ToArray();
            if (series.Length == 0) continue;
            for (int i = 0; i < series[0].Words.Count; i++)
            {
                // A number that counts the pages is no difference if the page has another place. One that stays the same can be a part of a date.
                if (!series.All(b => Numbered(b.Words[i],b.Sheet))) continue;
                var numbers = series.Select(b => b.Words[i].Key).ToArray();
                int kinds = numbers.Distinct().Count(), steps = 0;
                for (int k = 1; k < series.Length; k++)
                    if (int.TryParse(numbers[k-1],out int last) && int.TryParse(numbers[k],out int now) && now-last == series[k].Sheet.Number-series[k-1].Sheet.Number && now != last) steps++;
                if (kinds > 1 ? 2*kinds >= series.Length || 2*steps >= series.Length-1 : numbers[0] == series[0].Sheet.Document.PageCount.ToString() || series.Length == 1 && (numbers[0] == series[0].Sheet.Number.ToString() || numbers[0] == series[0].Sheet.Label))
                    foreach (var block in series) block.Words[i].Key = "#";
            }
        }
        // A chapter can be so short that its name does not stand on enough pages. Then its place tells what it is.
        var levels = sheets.SelectMany(s => s.Blocks.Where(b => b.Running && Edge(b)).Select(b => (Sheet:s,Place:Line(b))).Distinct()).GroupBy(l => l.Place).Where(g => g.Count() >= 3 && 2*g.Count() >= sheets.Count).Select(g => g.Key).ToHashSet();
        if (levels.Count != 0)
            foreach (var block in sheets.SelectMany(s => s.Blocks))
                block.Running |= Edge(block) && levels.Contains(Line(block));

        static (int,int,int) Line(ComparedBlock block) =>
            block.Box.Y < block.Sheet.Height/2 ? (0,(int)Math.Round(block.Box.Y),(int)Math.Round(block.Box.T-block.Box.Y)) : (1,(int)Math.Round(block.Sheet.Height-block.Box.T),(int)Math.Round(block.Box.T-block.Box.Y));
        static bool Counted(ComparedBlock block) => block.Words.TrueForAll(w => Numbered(w,block.Sheet));
    }

    static bool Edge(ComparedBlock block,double share = .15) => block.Box.T < share*block.Sheet.Height || block.Box.Y > (1-share)*block.Sheet.Height;

    // Headers have the same distance from the top, and footers from the bottom.
    static bool Level(ComparedBlock a,ComparedBlock b) => Math.Abs(a.Box.Y-b.Box.Y) < 2.5 || Math.Abs(a.Sheet.Height-a.Box.T-b.Sheet.Height+b.Box.T) < 2.5;

    static bool Numbered(ComparedWord word,ComparedSheet sheet) => word.Key == "#" || word.Key.All(char.IsAsciiDigit) || word.Key.Length != 0 && word.Key.Equals(sheet.Label,StringComparison.OrdinalIgnoreCase);

    static string Masked(ComparedBlock block) => string.Concat(block.Words.Select(w => (Numbered(w,block.Sheet) ? "#" : w.Key)+" "));

    // Pages.

    void PairSheets()
    {
        // Three words after each other tell which page it is, and its pictures do. If a page has little text, or if other pages have the
        // same one, its look tells more.
        var (text,look) = (Common(before.ConvertAll(Traits),after.ConvertAll(Traits)),Common(before.ConvertAll(Looks),after.ConvertAll(Looks)));
        var alike = text.Shared.Keys.Union(look.Shared.Keys).Select(p =>
        {
            var (i,k) = p;
            double said = .95*Math.Min(1,Math.Max(text.Count[i],text.Count[before.Count+k])/30d)*Math.Sqrt(Math.Max(text.Rare[i],text.Rare[before.Count+k]));
            return (Before:i,After:k,Sure:(float)(said*text.Shared.GetValueOrDefault(p)+(1-said)*look.Shared.GetValueOrDefault(p)));
        }).Where(s => s.Sure > .08).GroupBy(s => s.Before).SelectMany(g => g.OrderByDescending(s => s.Sure).ThenBy(s => Off(s.Before,s.After)).ThenBy(s => s.After).Take(20)).ToArray();
        // A page that has a far better one elsewhere has been moved.
        var (first,second) = (new float[before.Count],new float[after.Count]);
        foreach (var (i,k,sure) in alike) (first[i],second[k]) = (Math.Max(first[i],sure),Math.Max(second[k],sure));
        alike = [.. alike.Where(s => s.Sure > Math.Max(first[s.Before],second[s.After])-.4).OrderBy(s => s.Before).ThenByDescending(s => s.After)];

        // The pages that have the most in common, as far as they follow each other in both versions.
        var best = new (float Sum,int At)[after.Count+1];
        Array.Fill(best,(0,-1));
        var chain = new (float Sum,int Before)[alike.Length];
        for (int i = 0; i < alike.Length; i++)
        {
            var most = (Sum:0f,At:-1);
            for (int k = alike[i].After; k > 0; k -= k & -k)
                if (best[k].Sum > most.Sum) most = best[k];
            chain[i] = (most.Sum+alike[i].Sure,most.At);
            for (int k = alike[i].After+1; k < best.Length; k += k & -k)
                if (chain[i].Sum > best[k].Sum) best[k] = (chain[i].Sum,i);
        }
        for (int i = chain.Length == 0 ? -1 : Enumerable.Range(0,chain.Length).MaxBy(c => chain[c].Sum); i >= 0; i = chain[i].Before) Pair(before[alike[i].Before],after[alike[i].After],alike[i].Sure);
        // Pages that are at another place now.
        foreach (var (i,k,sure) in alike.OrderByDescending(s => s.Sure))
            if (sure >= .5 && before[i].Mate == null && after[k].Mate == null && !Empty(before[i]))
            {
                Pair(before[i],after[k],sure);
                before[i].Moved = after[k].Moved = true;
            }
        // As many pages as before between two that are known. Where nothing of a page is there any more, another one has taken its place.
        int from = 0;
        for (int i = 0, k = 0; i <= before.Count; i++)
        {
            if (i < before.Count && (before[i].Mate == null || before[i].Moved)) continue;
            int end = i < before.Count ? after.IndexOf(before[i].Mate!,k) : after.Count;
            var (gone,come) = (before[from..i].Where(s => s.Mate == null).ToArray(),after[k..end].Where(s => s.Mate == null).ToArray());
            if (gone.Length == come.Length)
                foreach (var (x,y) in gone.Zip(come))
                    if (Empty(x) == Empty(y) && (Math.Min(text.Count[before.IndexOf(x)],text.Count[before.Count+after.IndexOf(y)]) < 30 || text.Shared.ContainsKey((before.IndexOf(x),after.IndexOf(y))))) Pair(x,y);
            (from,k) = (i+1,end+1);
        }
        // In the order of the new version. What is gone stands where it has been.
        int next = 0;
        foreach (var sheet in after)
        {
            // Another page in the place of one that is gone stands behind it.
            Gone(sheet.Mate is { Moved:false } mate ? before.IndexOf(mate,next) : before.FindIndex(next,b => b.Mate != null && !b.Moved) is var known and >= 0 ? known : before.Count);
            pairs.Add((sheet.Mate,sheet));
            if (sheet.Mate is { Moved:false }) next++;
        }
        Gone(before.Count);
        for (int i = 0; i < pairs.Count; i++)
        {
            if (pairs[i].Before is { } old) old.Order = i;
            if (pairs[i].After is { } now) now.Order = i;
        }

        void Gone(int end)
        {
            for (; next < end; next++)
                if (before[next].Mate == null) pairs.Add((before[next],null));
        }

        static void Pair(ComparedSheet x,ComparedSheet y,float sure = 0) => (x.Mate,y.Mate,x.Sure,y.Sure) = (y,x,sure,sure);

        static bool Empty(ComparedSheet sheet) => sheet.Pictures.Count+sheet.Drawings.Count == 0 && sheet.Blocks.TrueForAll(b => b.Running || b.Words.Count == 0);

        // How far a page would be from where it is if only as many have come or gone as the whole document has more or less.
        int Off(int i,int k) => Math.Max(Math.Max(i+Math.Min(0,after.Count-before.Count)-k,k-i-Math.Max(0,after.Count-before.Count)),0);

        // How much each two pages have in common, how many traits each page has, and how much they tell it from the others.
        (Dictionary<(int,int),double> Shared,int[] Count,double[] Rare) Common(List<HashSet<long>> a,List<HashSet<long>> b)
        {
            var places = new Dictionary<long,(List<int> Before,List<int> After)>();
            for (int i = 0; i < a.Count; i++)
                foreach (long trait in a[i]) (places.TryGetValue(trait,out var at) ? at : places[trait] = ([],[])).Before.Add(i);
            for (int i = 0; i < b.Count; i++)
                foreach (long trait in b[i]) (places.TryGetValue(trait,out var at) ? at : places[trait] = ([],[])).After.Add(i);
            // What many pages have says little.
            var weight = places.ToDictionary(p => p.Key,p => 1d/Math.Max(p.Value.Before.Count,p.Value.After.Count));
            var all = a.Concat(b).ToArray();
            var total = Array.ConvertAll(all,t => t.Sum(x => weight[x]));
            var shared = new Dictionary<(int,int),double>();
            foreach (var (trait,(first,second)) in places)
            {
                token.ThrowIfCancellationRequested();
                if ((long)first.Count*second.Count > 40_000) continue;
                foreach (int i in first)
                    foreach (int k in second) shared[(i,k)] = shared.GetValueOrDefault((i,k))+weight[trait];
            }
            foreach (var (i,k) in shared.Keys.ToArray()) shared[(i,k)] /= Math.Max(total[i],total[a.Count+k]);
            return (shared,Array.ConvertAll(all,t => t.Count),[.. all.Select((t,i) => t.Count == 0 ? 0 : total[i]/t.Count)]);
        }

        static HashSet<long> Traits(ComparedSheet sheet)
        {
            var result = new HashSet<long>();
            var words = sheet.Blocks.Where(b => !b.Running).SelectMany(b => b.Words).Select(w => w.Key.GetHashCode()).ToArray();
            for (int i = 0; i < words.Length; i++)
            {
                if (i+2 < words.Length) result.Add(((long)HashCode.Combine(words[i],words[i+1]) << 32)+words[i+2]);
                if (words.Length < 30) result.Add(words[i]);
            }
            foreach (var picture in sheet.Pictures) result.Add(((long)picture.Key.GetHashCode() << 32)+1);
            return result;
        }

        // Where things stand, and what they look like. Empty pages are alike.
        static HashSet<long> Looks(ComparedSheet sheet)
        {
            var result = new HashSet<long>();
            foreach (var block in sheet.Blocks)
                if (!block.Running && block.Words is [{ Format:var format },..])
                {
                    result.Add(Said(block.Key,block.Box));
                    if (format != null) result.Add(Said(block.Key,(format.Size,format.Color,format.Font.GetHashCode(),(format.Bold ? 1 : 0)+(format.Italic ? 2 : 0))));
                }
            foreach (var picture in sheet.Pictures) result.Add(Said(picture.Key,picture.Box));
            foreach (var drawing in sheet.Drawings.Take(5000))
                if (drawing.Item is PdfDrawingItem item) result.Add(Said($"{item.Fill} {item.Line} {drawing.Form?.Length:0} {drawing.Form?.Area:0}",drawing.Box));
            if (result.Count == 0) result.Add(0);
            return result;

            static long Said(string what,(double X,double Y,double R,double T) at) =>
                ((long)HashCode.Combine(what,Math.Round(at.X),Math.Round(at.Y)) << 32)+HashCode.Combine(what.Length,Math.Round(at.R),Math.Round(at.T));
        }
    }

    // Text.

    void MatchText()
    {
        // What only one of two pages has several times can be a header or a footer in both.
        foreach (var (old,now) in pairs)
        {
            if (old == null || now == null) continue;
            Same(old,now);
            Same(now,old);
        }
        Match(Flow(before.Where(s => !s.Moved)),Flow(after.Where(s => !s.Moved)));
        foreach (var (old,now) in pairs)
        {
            if (old == null || now == null) continue;
            if (old.Moved) Match(Flow([old]),Flow([now]));
            var (a,b) = (Running(old),Running(now));
            Align([.. a.SelectMany(x => x.Words)],[.. b.SelectMany(x => x.Words)]);
        }

        static List<ComparedBlock> Flow(IEnumerable<ComparedSheet> sheets) => [.. sheets.SelectMany(s => s.Blocks).Where(b => !b.Running && b.Words.Count != 0)];

        static void Same(ComparedSheet one,ComparedSheet other)
        {
            foreach (var block in one.Blocks)
                if (block.Running && Masked(block) is var text)
                    foreach (var known in other.Blocks)
                        if (!known.Running && Edge(known) && Level(known,block) && Masked(known) == text)
                        {
                            known.Running = true;
                            for (int i = 0; i < known.Words.Count; i++)
                                if (block.Words[i].Key == "#") known.Words[i].Key = "#";
                        }
        }
    }

    static ComparedBlock[] Running(ComparedSheet sheet) => [.. sheet.Blocks.Where(b => b.Running && b.Words.Count != 0).OrderBy(b => Math.Round(b.Box.Y/4)).ThenBy(b => b.Box.X)];

    void Match(List<ComparedBlock> a,List<ComparedBlock> b)
    {
        // Whole paragraphs first, those on the same pages before all others. Only between them words are compared.
        Between(a,b,(blocks,other) => [.. blocks.Select((x,i) => x.Sheet.Mate == null || x.Sheet.Moved != x.Sheet.Mate.Moved || x.Sheet.Sure < .6 && x.Key.Length < 15 ? (x.Key,-1-2*i-other) : (x.Key,x.Sheet.Order))],
            (x,y) => Between(x,y,(blocks,_) => [.. blocks.Select(x => (x.Key,0))],(x,y) => Align([.. x.SelectMany(b => b.Words)],[.. y.SelectMany(b => b.Words)])));
        FindMoved(a.FindAll(Lost),b.FindAll(Lost));

        void Between(List<ComparedBlock> a,List<ComparedBlock> b,Func<List<ComparedBlock>,int,(string,int)[]> keys,Action<List<ComparedBlock>,List<ComparedBlock>> rest)
        {
            var (lone,other) = (Lone(a),Lone(b));
            var (x,y) = (keys(a,0),keys(b,1));
            int from = 0;
            foreach (var change in Slide(TextDifference.Between(x,y,token),x,y,k => k,(old,at,count) => old ? lone[at+count]-lone[at] : other[at+count]-other[at]).Append(new(a.Count,0,b.Count,0)))
            {
                for (; from < change.Before; from++) Pair(a[from],b[from+change.After-change.Before]);
                if (change.CountBefore != 0 && change.CountAfter != 0) rest(a.GetRange(change.Before,change.CountBefore),b.GetRange(change.After,change.CountAfter));
                from += change.CountBefore;
            }
        }

        static void Pair(ComparedBlock x,ComparedBlock y)
        {
            for (int i = 0; i < x.Words.Count; i++) (x.Words[i].Mate,y.Words[i].Mate) = (y.Words[i],x.Words[i]);
        }

        // How many paragraphs up to each one stand on pages that only this version has.
        static int[] Lone(List<ComparedBlock> blocks)
        {
            var result = new int[blocks.Count+1];
            for (int i = 0; i < blocks.Count; i++) result[i+1] = result[i]+(blocks[i].Sheet.Mate == null ? 1 : 0);
            return result;
        }

        // Whether hardly anything of a paragraph is there in the other version.
        static bool Lost(ComparedBlock block) => block.Words.Where(w => w.Mate == null).Sum(w => w.Key.Length) >= .8*block.Words.Sum(w => w.Key.Length);
    }

    /// <summary>Find the words that both versions have.</summary>
    void Align(ComparedWord[] a,ComparedWord[] b)
    {
        if (a.Length == 0 || b.Length == 0) return;
        int from = 0;
        var changes = Smooth(Slide(TextDifference.Between(Array.ConvertAll(a,w => w.Key),Array.ConvertAll(b,w => w.Key),token),a,b,w => w.Key,Whole),a,b);
        foreach (var change in changes.Append(new(a.Length,0,b.Length,0)))
        {
            for (; from < change.Before; from++)
            {
                var other = b[from+change.After-change.Before];
                (a[from].Mate,other.Mate) = (other,a[from]);
            }
            from += change.CountBefore;
        }

        // Whole paragraphs and sentences are more likely.
        int Whole(bool old,int at,int count)
        {
            var words = old ? a : b;
            return (words[at].Index == 0 ? 4 : 0)+(words[at+count-1].Index == words[at+count-1].Block.Words.Count-1 ? 4 : 0)+
                (at == 0 || words[at-1].Key is "." or "!" or "?" or ":" or ";" ? 2 : 0)+(words[at+count-1].Key is "." or "!" or "?" or ":" or ";" ? 2 : 0);
        }
    }

    // If "one. " comes into "It is one. Two", it can be the first "one" or the second one.
    static List<Change> Slide<T,TKey>(List<Change> changes,IReadOnlyList<T> a,IReadOnlyList<T> b,Func<T,TKey> key,Func<bool,int,int,int> sure) where TKey : IEquatable<TKey>
    {
        for (int i = 0; i < changes.Count; i++)
        {
            var change = changes[i];
            if (change.CountBefore != 0 && change.CountAfter != 0) continue;
            bool come = change.CountBefore == 0;
            var words = come ? b : a;
            int first = come ? change.After : change.Before, count = change.CountBefore+change.CountAfter;
            int low = i == 0 ? 0 : come ? changes[i-1].After+changes[i-1].CountAfter : changes[i-1].Before+changes[i-1].CountBefore;
            int high = i+1 == changes.Count ? words.Count : come ? changes[i+1].After : changes[i+1].Before;
            int from = first, to = first;
            while (from > low && key(words[from-1]).Equals(key(words[from+count-1]))) from--;
            while (to+count < high && key(words[to]).Equals(key(words[to+count]))) to++;
            int best = first, most = sure(!come,first,count);
            for (int k = from; k <= to; k++)
                if (sure(!come,k,count) is var value && value > most) (best,most) = (k,value);
            changes[i] = change with { Before = change.Before+best-first,After = change.After+best-first };
        }
        return changes;
    }

    // What two changes have between them only by chance, like the articles of a sentence that is another one now, belongs to them.
    static List<Change> Smooth(List<Change> changes,ComparedWord[] a,ComparedWord[] b)
    {
        var result = new List<Change>();
        foreach (var change in changes)
        {
            var now = change;
            while (result.Count != 0)
            {
                var last = result[^1];
                int first = last.Before+last.CountBefore, between = now.Before-first, least = Math.Min(Size(last),Size(now)), same = Letters(a,first,between);
                bool single = last.CountBefore+now.CountBefore == 0 || last.CountAfter+now.CountAfter == 0;
                if (between > 6 || (single ? 3*same : same) > least) break;
                now = new(last.Before,now.Before+now.CountBefore-last.Before,last.After,now.After+now.CountAfter-last.After);
                result.RemoveAt(result.Count-1);
            }
            result.Add(now);
        }
        return result;

        int Size(Change change) => Math.Max(Letters(a,change.Before,change.CountBefore),Letters(b,change.After,change.CountAfter));

        static int Letters(ComparedWord[] words,int first,int count)
        {
            int sum = 0;
            for (int i = 0; i < count; i++) sum += words[first+i].Key.Length;
            return sum;
        }
    }

    // Paragraphs that are at another place now.
    void FindMoved(List<ComparedBlock> gone,List<ComparedBlock> come)
    {
        if (gone.Count == 0 || come.Count == 0) return;
        var known = new Dictionary<string,List<ComparedBlock>>(StringComparer.Ordinal);
        foreach (var block in come) (known.TryGetValue(block.Key,out var list) ? list : known[block.Key] = []).Add(block);
        foreach (var block in gone)
            if (known.TryGetValue(block.Key,out var list) && list.Where(o => o.Mate == null && (block.Key.Length >= 15 || Stays(block,o))).MinBy(o => Way(block,o)) is { } same) Pair(block,same);
        // The others by the words that follow each other in them.
        var traits = new Dictionary<(string,string,string),List<ComparedBlock>>();
        foreach (var block in come)
            if (block.Mate == null)
                foreach (var trait in Traits(block)) (traits.TryGetValue(trait,out var list) ? list : traits[trait] = []).Add(block);
        var alike = new List<(ComparedBlock Before,ComparedBlock After,double Sure)>();
        foreach (var block in gone)
        {
            token.ThrowIfCancellationRequested();
            if (block.Mate != null) continue;
            var shared = new Dictionary<ComparedBlock,int>();
            var own = Traits(block);
            foreach (var trait in own)
                if (traits.TryGetValue(trait,out var list) && list.Count <= 20)
                    foreach (var other in list) shared[other] = shared.GetValueOrDefault(other)+1;
            foreach (var (other,count) in shared)
                if (count >= 4 && (double)count/Math.Max(own.Count,other.Words.Count-2) is var sure && sure >= .5) alike.Add((block,other,sure));
        }
        foreach (var (old,now,_) in alike.OrderByDescending(x => x.Sure))
            if (old.Mate == null && now.Mate == null) Pair(old,now);

        void Pair(ComparedBlock x,ComparedBlock y)
        {
            foreach (var word in x.Words.Concat(y.Words))
                if (word.Mate != null) (word.Mate.Mate,word.Mate) = (null,null);
            (x.Mate,y.Mate) = (y,x);
            Align([.. x.Words],[.. y.Words]);
        }

        static HashSet<(string,string,string)> Traits(ComparedBlock block) =>
            [.. Enumerable.Range(0,Math.Max(0,block.Words.Count-2)).Select(i => (block.Words[i].Key,block.Words[i+1].Key,block.Words[i+2].Key))];

        static double Way(ComparedBlock x,ComparedBlock y) => (x.Sheet.Mate == y.Sheet ? 0 : 1e5)+Math.Abs(x.Box.X-y.Box.X)+Math.Abs(x.Box.Y-y.Box.Y);
    }

    // Whether something that is drawn at another time stands at the same place.
    static bool Stays(ComparedBlock x,ComparedBlock y) => x.Sheet.Mate == y.Sheet && Math.Abs(x.Box.X-y.Box.X)+Math.Abs(x.Box.Y-y.Box.Y) < 4;

    // Pages that have come or have gone with everything on them. If a text has become longer, its last page says nothing new.
    void FindWhole()
    {
        foreach (var sheet in before.Concat(after))
        {
            if (sheet.Mate != null) continue;
            var words = sheet.Blocks.Where(b => !b.Running).SelectMany(b => b.Words).ToArray();
            sheet.Whole = 2*words.Where(w => w.Mate != null).Sum(w => w.Key.Length) <= words.Sum(w => w.Key.Length);
        }
    }

    // Differences.

    void Add(PdfDifference difference,(int Sheet,int Item,int At) place)
    {
        found.Add((difference,place));
        foreach (var (sheets,where) in new[] { (before,difference.Before),(after,difference.After) })
            if (where != null)
                foreach (var sheet in sheets)
                    if (sheet.Number == where.Page) sheet.Changed = true;
    }

    void ComparePages()
    {
        foreach (var (old,now) in pairs)
        {
            var (x,y) = (Page(old),Page(now));
            if (old == null || now == null)
            {
                if ((old ?? now)!.Whole) Add(new(old == null ? PdfDifferenceKind.Inserted : PdfDifferenceKind.Deleted,PdfComparedContent.Pages) { Before = x,After = y },(Order(old,now),-2,0));
                continue;
            }
            if (old.Moved) Add(new(PdfDifferenceKind.Moved,PdfComparedContent.Pages) { Before = x,After = y },(Order(old,now),-2,0));
            if (Math.Abs(old.Width-now.Width) > .5 || Math.Abs(old.Height-now.Height) > .5) Add(new(PdfDifferenceKind.Changed,PdfComparedContent.Pages) { Before = x,After = y },(Order(old,now),-1,0));
        }

        static PdfDifferencePlace? Page(ComparedSheet? sheet) => sheet == null ? null : new(sheet.Number,[PdfQuad.Of(new(0,0,sheet.Width,sheet.Height))]);
        static int Order(ComparedSheet? old,ComparedSheet? now) => (now ?? old)!.Order;
    }

    void CompareText()
    {
        Report([.. Flow(before.Where(s => !s.Moved))],[.. Flow(after.Where(s => !s.Moved))]);
        foreach (var (old,now) in pairs)
            if (old is { Moved:true }) Report([.. Flow([old])],[.. Flow([now!])]);
        foreach (var block in before.SelectMany(s => s.Blocks))
        {
            if (block.Mate is not { } other) continue;
            if (Wants(PdfComparedContent.Text) && !Stays(block,other) && !Along(block.Sheet,block.Box,other.Sheet,other.Box))
                Add(new(PdfDifferenceKind.Moved,PdfComparedContent.Text) { Before = Place([.. block.Words]),After = Place([.. other.Words]) },(other.Sheet.Order,other.Item.Index,-1));
            Report([.. block.Words],[.. other.Words]);
        }
        var known = new HashSet<string>();
        foreach (var (old,now) in pairs)
            if (old != null && now != null) Report([.. Running(old).SelectMany(b => b.Words)],[.. Running(now).SelectMany(b => b.Words)],known);

        static IEnumerable<ComparedWord> Flow(IEnumerable<ComparedSheet> sheets) => sheets.SelectMany(s => s.Blocks).Where(b => !b.Running && b.Mate == null).SelectMany(b => b.Words);
    }

    /// <param name="known">What has been found in the headers and footers of earlier pages, if these are some.</param>
    void Report(ComparedWord[] a,ComparedWord[] b,HashSet<string>? known = null)
    {
        for (int i = 0, k = 0; i < a.Length || k < b.Length;)
        {
            var (x,y) = (i,k);
            while (i < a.Length && a[i].Mate == null) i++;
            while (k < b.Length && b[k].Mate == null) k++;
            if (i != x || k != y)
            {
                if (Wants(PdfComparedContent.Text)) Differ(a,x,i,b,y,k,known);
                continue;
            }
            while (i < a.Length && k < b.Length && a[i].Mate == b[k])
            {
                // Words with the same difference in their look.
                var (from,to,first,second) = (i,k,a[i],b[k]);
                (i,k) = (i+1,k+1);
                if (!Wants(PdfComparedContent.Formatting) || Like(first.Format,second.Format)) continue;
                while (i < a.Length && k < b.Length && a[i].Mate == b[k] && a[i].Block == first.Block && b[k].Block == second.Block && Like(a[i].Format,first.Format) && Like(b[k].Format,second.Format)) (i,k) = (i+1,k+1);
                Tell(new(PdfDifferenceKind.Changed,PdfComparedContent.Formatting)
                {
                    Before = Place(a[from..i]) with { Format = first.Format },After = Place(b[to..k]) with { Format = second.Format }
                },second,known);
            }
        }
    }

    static bool Like(PdfTextFormat? a,PdfTextFormat? b) => a == null || b == null || a.Font.Equals(b.Font,StringComparison.OrdinalIgnoreCase) && Math.Abs(a.Size-b.Size) <= Math.Max(.15,.01*a.Size) &&
        a.Bold == b.Bold && a.Italic == b.Italic && a.Underline == b.Underline && a.StrikeOut == b.StrikeOut && Near(a.Color,b.Color);

    // The same color can come out of another way to say it.
    static bool Near(uint a,uint b)
    {
        for (int shift = 0; shift < 24; shift += 8)
            if (Math.Abs((int)(a >> shift & 255)-(int)(b >> shift & 255)) > 10) return false;
        return true;
    }

    void Tell(PdfDifference difference,ComparedWord place,HashSet<string>? known)
    {
        if (known != null) difference = difference with { Repeated = !known.Add($"{difference.Kind} {difference.Content} {difference.Before?.Text}\n{difference.After?.Text}\n{difference.Before?.Format}{difference.After?.Format}") };
        Add(difference,(place.Block.Sheet.Order,place.Block.Item.Index,place.Start));
    }

    // Words that only one of the versions has, or that are different ones.
    void Differ(ComparedWord[] a,int fromA,int toA,ComparedWord[] b,int fromB,int toB,HashSet<string>? known)
    {
        var gone = a[fromA..toA].Where(w => !w.Block.Sheet.Whole).ToArray();
        var come = b[fromB..toB].Where(w => !w.Block.Sheet.Whole).ToArray();
        if (gone.Length+come.Length == 0 || Said(gone) == Said(come)) return;
        var (old,now) = (Parts(gone),Parts(come));
        // What stands within a paragraph takes the place of what has been there. Whole paragraphs do so one by one if there are as many.
        bool begins = gone.Length != 0 && come.Length != 0 && gone[0] == a[fromA] && come[0] == b[fromB] && (gone[0].Index != 0 || come[0].Index != 0);
        bool ends = gone.Length != 0 && come.Length != 0 && gone[^1] == a[toA-1] && come[^1] == b[toB-1] && (gone[^1].Index != gone[^1].Block.Words.Count-1 || come[^1].Index != come[^1].Block.Words.Count-1);
        int first = 0, second = 0, last = old.Count, end = now.Count;
        if (old.Count == now.Count)
            for (; first < last; first++, second++) Both(old[first],now[second]);
        else
        {
            if (begins) Both(old[first++],now[second++]);
            (ComparedWord[],ComparedWord[])? rest = ends && first < last && second < end ? (old[--last],now[--end]) : null;
            for (; first < last; first++) Gone(old[first]);
            for (; second < end; second++) Come(now[second]);
            if (rest is var (x,y)) Both(x,y);
        }

        // Where a word has been divided at the end of a page says nothing.
        static string Said(ComparedWord[] words)
        {
            var result = new StringBuilder();
            foreach (var word in words)
                if (word.Key != "-" || word.Index != word.Block.Words.Count-1) result.Append(word.Key);
            return result.ToString();
        }

        static List<ComparedWord[]> Parts(ComparedWord[] words)
        {
            var result = new List<ComparedWord[]>();
            for (int i = 0, start = 0; i < words.Length; i++)
                if (i+1 == words.Length || words[i+1].Block != words[i].Block)
                {
                    result.Add(words[start..(i+1)]);
                    start = i+1;
                }
            return result;
        }

        void Both(ComparedWord[] x,ComparedWord[] y) => Tell(new(PdfDifferenceKind.Changed,PdfComparedContent.Text) { Before = Place(x),After = Place(y) },y[0],known);

        void Gone(ComparedWord[] x)
        {
            var place = Cursor(b,fromB,toB,Follows(a,fromA,toA,x));
            Tell(new(PdfDifferenceKind.Deleted,PdfComparedContent.Text) { Before = Place(x),After = place?.Place },place?.Word ?? x[0],known);
        }

        void Come(ComparedWord[] y) => Tell(new(PdfDifferenceKind.Inserted,PdfComparedContent.Text) { Before = Cursor(a,fromA,toA,Follows(b,fromB,toB,y))?.Place,After = Place(y) },y[0],known);

        // Whether words belong to what is before them rather than to what is behind them.
        static bool Follows(ComparedWord[] words,int from,int to,ComparedWord[] part)
        {
            if (part[0].Index != 0) return true;
            return part[^1].Index == part[^1].Block.Words.Count-1 && Way(words.ElementAtOrDefault(from-1)?.Block) < Way(words.ElementAtOrDefault(to)?.Block);

            double Way(ComparedBlock? other) => other?.Sheet == part[0].Block.Sheet ? Gap(part[0].Block.Box,other.Box) : double.MaxValue;
        }
    }

    static PdfDifferencePlace Place(ComparedWord[] words)
    {
        var item = words[0].Block.Item;
        var range = new PdfTextRange(words[0].Start,words[^1].End-words[0].Start);
        return new(item.Page,item.Places.Areas(range)) { Text = item.Text.Substring(range.Start,range.Length) };
    }

    /// <summary>Where something would stand that this version does not have: behind the word before it, or before the one behind it.</summary>
    static (PdfDifferencePlace Place,ComparedWord Word)? Cursor(ComparedWord[] words,int from,int to,bool within)
    {
        var (left,right) = (words.ElementAtOrDefault(from-1),words.ElementAtOrDefault(to));
        bool behind = left != null && (within || right == null);
        if ((behind ? left : right) is not { } word) return null;
        var areas = word.Block.Item.Places.Areas(new(word.Start,word.End-word.Start));
        if (areas.Count == 0) return null;
        var area = behind ? areas[^1] : areas[0];
        var line = behind ? new PdfQuad(area.TopRight,area.TopRight,area.BottomRight,area.BottomRight) : new PdfQuad(area.TopLeft,area.TopLeft,area.BottomLeft,area.BottomLeft);
        return (new(word.Block.Sheet.Number,[line]),word);
    }
}
