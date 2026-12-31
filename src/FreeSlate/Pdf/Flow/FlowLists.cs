using System.Globalization;
using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

enum FlowCounting { Bullet, Decimal, LowerLetter, UpperLetter, LowerRoman, UpperRoman }

/// <summary>What the entries on one level of a list begin with.</summary>
/// <param name="text">The bullet, or the number with "%1" for that of the first level, "%2" for that of the second and so on.</param>
sealed class FlowLevel(FlowCounting kind,string text,FlowLook look,int start)
{
    internal readonly FlowCounting Kind = kind;
    internal readonly string Text = text;
    internal readonly FlowLook Look = look;
    internal readonly int Start = start;
    /// <summary>The number of its last entry.</summary>
    internal int Last = start-1;
    /// <summary>Where the bullet or the number begins and ends, and where the text behind it begins, from the left edge of its room.</summary>
    internal (double From,double To,double Body) Place;
    /// <summary>Whether numbers with more digits begin further to the left.</summary>
    internal bool Ends;
    /// <summary>Whether only a space stands behind it.</summary>
    internal bool Close;
    /// <summary>The indents of its entries, and where their text begins if that is not where their lines do.</summary>
    internal double Left, Indent;
    internal double? Stop;
    internal readonly List<FlowPassage> Entries = [];
}

/// <summary>A list with one or more levels.</summary>
sealed class FlowList
{
    internal readonly List<FlowLevel> Levels = [];
    /// <summary>The level of its last entry.</summary>
    internal int Depth;
    /// <summary>Whether it numbers headings.</summary>
    internal bool Heads;
    /// <summary>Its number in the new document.</summary>
    internal int Number;
}

sealed partial class FlowDocument
{
    internal readonly List<FlowList> Lists = [];

    readonly record struct Counted(FlowCounting Kind,string Before,int[] Values,string Behind);

    [GeneratedRegex(@"^(\D{0,3}?)(\d{1,4}(?:\.\d{1,3}){0,7})(\D{0,2})$",RegexOptions.CultureInvariant)]
    private static partial Regex Digits();
    [GeneratedRegex(@"^(\(?)([ivxlcdm]{1,8}|[IVXLCDM]{1,8})([.):]{1,2})$",RegexOptions.CultureInvariant)]
    private static partial Regex Roman();
    [GeneratedRegex(@"^(\(?)([A-Za-z])([.):]{1,2})$",RegexOptions.CultureInvariant)]
    private static partial Regex Single();

    // The ways in which what stands before an entry can be meant. "i." can be a number or a letter.
    static IEnumerable<Counted> Counts(string label)
    {
        if (Digits().Match(label) is { Success:true } digits)
        {
            yield return new(FlowCounting.Decimal,digits.Groups[1].Value,[.. digits.Groups[2].Value.Split('.').Select(v => int.Parse(v,CultureInfo.InvariantCulture))],digits.Groups[3].Value);
            yield break;
        }
        if (Single().Match(label) is { Success:true } letter)
        {
            char c = letter.Groups[2].Value[0];
            yield return new(char.IsLower(c) ? FlowCounting.LowerLetter : FlowCounting.UpperLetter,letter.Groups[1].Value,[char.ToLowerInvariant(c)-'a'+1],letter.Groups[3].Value);
        }
        if (Roman().Match(label) is { Success:true } roman && Count(roman.Groups[2].Value) is int value && Written(value) == roman.Groups[2].Value.ToLowerInvariant())
            yield return new(char.IsLower(roman.Groups[2].Value[0]) ? FlowCounting.LowerRoman : FlowCounting.UpperRoman,roman.Groups[1].Value,[value],roman.Groups[3].Value);
        if (label.Length == 1 && !char.IsLetterOrDigit(label[0]) || label == "o") yield return new(FlowCounting.Bullet,label,[1],"");

        static string Written(int number)
        {
            string result = "";
            foreach (var (value,sign) in new[] { (1000,"m"),(900,"cm"),(500,"d"),(400,"cd"),(100,"c"),(90,"xc"),(50,"l"),(40,"xl"),(10,"x"),(9,"ix"),(5,"v"),(4,"iv"),(1,"i") })
                for (; number >= value; number -= value) result += sign;
            return result;
        }
    }

    // Bullets and numbers that Word can set by itself.
    void List()
    {
        var recent = new List<FlowList>();
        foreach (var passage in Passages.ToArray())
        {
            if (passage.Label is not { } label) continue;
            var place = (label.From,label.To,label.Body);
            var counts = Counts(label.Text).ToArray();
            FlowList? list = null;
            FlowLevel? level = null;
            bool heads = passage.Style.Level != null;
            foreach (var known in recent.OrderBy(l => l.Heads == heads ? 0 : 1))
            {
                foreach (var count in counts)
                    if ((level = Next(known,count,place,label.Look)) != null) break;
                if (level == null) continue;
                list = known;
                break;
            }
            if (level == null)
            {
                // "i." begins with one, "v." is a letter then.
                var first = counts.Where(c => c.Kind is not (FlowCounting.LowerRoman or FlowCounting.UpperRoman) || c.Values[0] == 1).OrderBy(c => c.Kind is FlowCounting.LowerRoman or FlowCounting.UpperRoman ? 0 : 1).Cast<Counted?>().FirstOrDefault();
                if (first is not { } count) continue;
                list = new() { Heads = heads };
                // The levels above it that have no entries.
                for (int i = 0; i < count.Values.Length; i++)
                    list.Levels.Add(level = new(count.Kind,Pattern(count,i+1),label.Look,count.Values[i]) { Place = place, Last = count.Values[i]-(i+1 == count.Values.Length ? 1 : 0) });
                Lists.Add(list);
            }
            recent.Remove(list!);
            recent.Insert(0,list!);
            if (recent.Count(l => !l.Heads) > 8) recent.Remove(recent.FindLast(l => !l.Heads)!);
            list!.Depth = list.Levels.IndexOf(level!);
            for (int i = list.Depth+1; i < list.Levels.Count; i++) list.Levels[i].Last = list.Levels[i].Start-1;
            level!.Last++;
            level.Entries.Add(passage);
            passage.Entry = (list,list.Depth);
        }
        // A single number is a word like others.
        foreach (var list in Lists)
        {
            if (list.Levels.Sum(l => l.Entries.Count) is var all && all > 1 || list.Levels[0].Kind == FlowCounting.Bullet || list.Levels is [{ Start:1 }]) continue;
            foreach (var passage in list.Levels.SelectMany(l => l.Entries)) passage.Entry = null;
        }
        Lists.RemoveAll(l => !l.Levels.Exists(v => v.Entries.Exists(e => e.Entry != null)));
        foreach (var level in Lists.SelectMany(l => l.Levels)) Place(level);
        for (int i = 0; i < Lists.Count; i++) Lists[i].Number = i+1;
        var style = new FlowStyle("ListParagraph","List Paragraph",Normal.Look) { Alignment = Normal.Alignment, Factor = Normal.Factor, Exact = Normal.Exact, Left = 36 };
        foreach (var passage in Passages)
            if (passage.Entry != null && passage.Style == Normal) passage.Style = Styles[style.Id] = style;
            // The text behind a number that belongs to no list begins behind a tab as well.
            else if (passage is { Entry:null, Backwards:false, First.Label: not null, Label: { } label } && label.Body-label.To > .45*passage.Look.Size)
            {
                passage.First.Part();
                if (Math.Abs(label.Body-passage.Left) > 1.5) passage.Stops.Insert(0,new(passage.Room.Left+label.Body,PdfTextAlignment.Left,null));
            }

        static string Pattern(Counted count,int depth) => count.Kind == FlowCounting.Bullet ? count.Before : count.Before+string.Join('.',Enumerable.Range(1,depth).Select(i => "%"+i))+count.Behind;

        // The level on which an entry follows the last one of a list.
        static FlowLevel? Next(FlowList list,Counted count,(double From,double To,double Body) place,FlowLook look)
        {
            var levels = list.Levels;
            if (count.Values.Length > 1)
            {
                // "3.1" follows "3".
                int depth = count.Values.Length-1;
                if (levels.Count < depth || levels[0].Kind != FlowCounting.Decimal || levels.Take(depth).Where((l,i) => l.Last != count.Values[i]).Any()) return null;
                string pattern = Pattern(count,depth+1);
                if (levels.Count == depth && count.Values[^1] < 3) levels.Add(new(count.Kind,pattern,look,count.Values[^1]) { Place = place });
                return levels.Count > depth && levels[depth].Text == pattern && levels[depth].Last+1 == count.Values[^1] ? levels[depth] : null;
            }
            bool bullet = count.Kind == FlowCounting.Bullet;
            for (int i = Math.Min(list.Depth+1,levels.Count-1); i >= 0; i--)
            {
                var level = levels[i];
                if (level.Kind != count.Kind || level.Text != Pattern(count,1).Replace("%1","%"+(i+1)) || !bullet && level.Last+1 != count.Values[0] || bullet && (level.Look.Font != look.Font || level.Look.Color != look.Color)) continue;
                var known = level.Place;
                if (Math.Abs(known.From-place.From) < 2 && Math.Abs(known.Body-place.Body) < 2 || !bullet && (Math.Abs(known.To-place.To) < 1.5 || Math.Abs(known.Body-place.Body) < 2 || Math.Abs(known.From-place.From) < 2)) return level;
            }
            // One that begins further to the right is part of the last entry.
            var last = levels[list.Depth];
            if (list.Depth+1 != levels.Count || levels.Count > 8 || place.From < last.Place.From+4 || place.From > last.Place.From+90 || !bullet && count.Values[0] != 1 || levels.Exists(l => l.Text.Contains("%1.%2",StringComparison.Ordinal))) return null;
            var added = new FlowLevel(count.Kind,Pattern(count,1).Replace("%1","%"+(levels.Count+1)),look,1) { Place = place };
            levels.Add(added);
            return added;
        }
    }

    // The indents that most entries of a level have.
    static void Place(FlowLevel level)
    {
        if (level.Entries.Count == 0)
        {
            (level.Left,level.Indent) = (level.Place.Body,level.Place.From-level.Place.Body);
            return;
        }
        var places = level.Entries.ConvertAll(e => e.Label!.Value is var l ? (l.From,l.To,l.Body,e.Look.Size) : default);
        level.Ends = level.Kind != FlowCounting.Bullet && places.Max(p => p.From)-places.Min(p => p.From) > 1.5 && places.Max(p => p.To)-places.Min(p => p.To) < 1;
        foreach (var (entry,place) in level.Entries.Zip(places))
        {
            // An entry with one line does not tell where its next one would begin: under its text, if others do not say something else.
            double from = level.Ends ? place.To : place.From;
            (entry.Left,entry.Indent) = (entry.Main.Rows > 1 ? entry.Left : place.Body,0);
            entry.Indent = from-entry.Left;
        }
        var usual = level.Entries.Where(e => e.Main.Rows > 1).DefaultIfEmpty(level.Entries[0]).GroupBy(e => (Math.Round(e.Left),Math.Round(e.Indent))).MaxBy(g => g.Count())!.First();
        (level.Left,level.Indent) = (usual.Left,usual.Indent);
        var own = places[level.Entries.IndexOf(usual)];
        double gap = own.Body-own.To;
        level.Close = Math.Abs(own.Body-level.Left) > 1.5 && gap < .45*own.Size;
        if (!level.Close && Math.Abs(own.Body-level.Left) > 1.5) level.Stop = own.Body;
        foreach (var entry in level.Entries)
        {
            if (entry.Main.Rows == 1 && Math.Abs(entry.Left+entry.Indent-level.Left-level.Indent) < 1.5) (entry.Left,entry.Indent) = (level.Left,level.Indent);
            if (Math.Abs(entry.Left-level.Left) < 1.2) entry.Left = level.Left;
            if (Math.Abs(entry.Indent-level.Indent) < 1.2) entry.Indent = level.Indent;
        }
    }
}
