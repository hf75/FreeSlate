using System.Globalization;

namespace FreeSlate.Pdf;

/// <summary>What stands above or below the text of a page and does not belong to it: a header or a footer.</summary>
/// <param name="key">What it says and how, with the same sign for all page numbers. Pages with the same key have the same header.</param>
/// <param name="distance">How far it is from the edge of the page.</param>
sealed class FlowMargin(string key,List<FlowItem> items,double distance)
{
    internal readonly string Key = key;
    internal readonly List<FlowItem> Items = items;
    internal readonly double Distance = distance;
}

sealed partial class FlowDocument
{
    internal sealed record Margins(FlowMargin Above,FlowMargin Below)
    {
        internal FlowBorder? Border { get; init; }
        internal string Key => Above.Key+"\n\n"+Below.Key;
    }

    readonly Dictionary<FlowSheet,Margins> margins = [];

    /// <summary>Whether left pages have other headers than right ones.</summary>
    internal bool Paired;

    // The headers and footers of a page. What stands in them is taken from the other things.
    Margins Margin(FlowSheet sheet,List<Thing> things)
    {
        var own = things.FindAll(t => Running(t));
        foreach (var thing in own) things.Remove(thing);
        var room = new FlowRoom(0,0,sheet.Width,sheet.Height);
        return new(Make(true),Make(false)) { Border = borders.GetValueOrDefault(sheet) };

        FlowMargin Make(bool above)
        {
            var part = own.FindAll(t => t.Box.Y < sheet.Height/2 == above);
            // A line between them and the text that is closer to them.
            if (part.Count != 0 && things.Count != 0 && !Celled)
            {
                double edge = above ? part.Max(t => t.Box.T) : part.Min(t => t.Box.Y), text = above ? things.Min(t => t.Box.Y) : things.Max(t => t.Box.T);
                foreach (var rule in sheet.Rules)
                    if (rule.Across && !rule.Used && rule.To-rule.From > .3*sheet.Width && (above ? rule.At-edge : edge-rule.At) is > -3 and < 20 && Math.Abs(rule.At-text) > Math.Abs(rule.At-edge) && rule.At < text == above)
                        repeated.TryAdd(rule.Mark,"line "+Math.Round(rule.At));
            }
            var figures = Ornaments(sheet,above,out string ornaments);
            string key = string.Join('\n',part.SelectMany(Texts).OrderBy(t => t.First).ThenBy(t => t.Box.X).Select(t => string.Create(CultureInfo.InvariantCulture,$"{t.Look.Font} {t.Look.Size} {t.Look.Color:x} {string.Join(' ',t.Known.Words.Select(w => w.Key))}")))+"\n"+ornaments;
            figures.AddRange(part.Where(t => t.Text is { Flat:false }).Select(t => Figure(t.Text!)));
            var items = Stack(sheet,part.FindAll(t => t.Text is not { Flat:false }),room);
            double distance = items.Count == 0 ? 36 : above ? items.Min(Upper) : sheet.Height-items.Max(Lower);
            if (figures.Count != 0)
            {
                if (items.Find(i => i is FlowPassage) is not { } home) items.Insert(0,home = new FlowFigure(sheet) { LastSheet = sheet, Box = (0,distance,1,distance) });
                foreach (var figure in figures) figure.Fixed = true;
                home.Figures.AddRange(figures);
            }
            return new(key,items,distance);
        }

        static bool Running(Thing thing) => thing.Text is { } text ? text.Known.Running : thing.Item is FlowTable && Texts(thing).ToArray() is { Length:>0 } texts && texts.All(t => t.Known.Running);
    }

    // All texts of something.
    static IEnumerable<FlowText> Texts(Thing thing) => thing.Text is { } text ? [text] : thing.Item is FlowTable table ? table.Cells.SelectMany(c => c.Things).SelectMany(Texts) : [];

    // On which pages something else than before begins to stand above or below the text. The first page of a part can be different from the others, and left
    // pages from right ones.
    HashSet<FlowSheet> Changes()
    {
        var keys = Sheets.ConvertAll(s => margins[s].Key);
        var result = new HashSet<FlowSheet>();
        for (int i = 0; i < Sheets.Count;)
        {
            result.Add(Sheets[i]);
            int same = i+1, paired = i+3;
            // Its first page can be the only one with a border, or the only one without it.
            if (same < Sheets.Count && (margins[Sheets[i]].Border == null || margins[Sheets[same]].Border == null || Alike(i,same)))
                for (same++; same < Sheets.Count && keys[same] == keys[i+1] && Alike(i+1,same);) same++;
            if (paired < Sheets.Count && !Alike(i+1,i+2)) paired = i;
            while (paired < Sheets.Count && paired > i && keys[paired] == keys[paired-2] && Alike(i+1,paired)) paired++;
            i = paired > same+2 && paired >= i+4 ? paired : same;
        }
        return result;

        bool Alike(int a,int b) => margins[Sheets[a]].Border is not { } one ? margins[Sheets[b]].Border == null : margins[Sheets[b]].Border is { } other && one.Alike(other);
    }

    // The headers and footers of a section.
    void Attach(FlowSection section,List<FlowSheet> sheets)
    {
        section.Sheets.AddRange(sheets);
        if (sheets.Count == 0) return;
        section.Border = sheets.Skip(1).Select(borders.GetValueOrDefault).FirstOrDefault(b => b != null);
        section.Framed = section.Border == null ? true : borders.ContainsKey(sheets[0]) ? null : false;
        section.Border ??= borders.GetValueOrDefault(sheets[0]);
        if (sheets.Count == 1) section.Framed = null;
        var own = sheets.ConvertAll(s => margins[s]);
        var number = sheets.ConvertAll(Shown);
        for (int i = 0; i < number.Count; i++) section.Number ??= number[i]-i;
        // Measured: Excel counts all pages that it prints for this, whatever numbers they show.
        int first = Celled ? Sheets.IndexOf(sheets[0])+1 : section.Number ?? Sheets.IndexOf(sheets[0])+1;
        section.First = own.Count > 1 && own[0].Key != own[1].Key && !(own.Count > 2 && own[0].Key == own[2].Key) ? own[0] : null;
        var rest = section.First == null ? own : own.Skip(1).ToList();
        int skipped = own.Count-rest.Count;
        var odd = rest.Where((_,i) => (first+skipped+i)%2 != 0).ToArray();
        var even = rest.Where((_,i) => (first+skipped+i)%2 == 0).ToArray();
        section.Usual = Most(rest);
        Near();
        if (rest.Count < 3 || Most(odd) is not { } right || Most(even) is not { } left || right.Key == left.Key) return;
        (section.Usual,section.Even,Paired) = (right,left,true);
        Near();

        // Those of one section have the same distance from the edge of the page.
        void Near()
        {
            Margins[] all = [.. new[] { section.First, section.Even, section.Usual }.OfType<Margins>()];
            section.Header = all.Where(m => m.Above.Items.Count != 0).Select(m => m.Above.Distance).DefaultIfEmpty(36).Min();
            section.Footer = all.Where(m => m.Below.Items.Count != 0).Select(m => m.Below.Distance).DefaultIfEmpty(36).Min();
        }

        static Margins? Most(IEnumerable<Margins> margins) => margins.GroupBy(m => m.Key).MaxBy(g => g.Count())?.First();
    }

    // 17.10.1. If left pages have other headers than right ones, sections with few pages have to say on which side theirs stand.
    void Pair()
    {
        FlowSection? before = null;
        foreach (var section in Sections)
        {
            if (section.Usual is not { } usual) continue;
            int first = section.Number ?? Sheets.IndexOf(section.Sheets[0])+1, skipped = section.First == null ? 0 : 1;
            if (section.Even == null)
            {
                bool odd = Enumerable.Range(first+skipped,Math.Max(1,section.Sheets.Count-skipped)).Any(n => n%2 != 0);
                section.Even = section.Sheets.Count-skipped > 1 ? usual : odd ? before?.Even ?? usual : usual;
                if (section.Sheets.Count-skipped < 2 && !odd) section.Usual = before?.Usual ?? usual;
            }
            before = section;
        }
    }

    // The number that a page shows for itself.
    static int? Shown(FlowSheet sheet)
    {
        foreach (var text in sheet.Texts)
            if (text.Known.Running)
                foreach (var (start,end,kind) in text.Numbers)
                    if (kind == FlowNumber.Page && Count(text.Text[start..end]) is int number) return number;
        return null;
    }

    /// <summary>What a number in digits or Roman letters says.</summary>
    internal static int? Count(string text)
    {
        if (int.TryParse(text,NumberStyles.None,CultureInfo.InvariantCulture,out int number)) return number;
        int sum = 0, last = int.MaxValue;
        foreach (char c in text.ToLowerInvariant())
        {
            int value = c switch { 'i' => 1, 'v' => 5, 'x' => 10, 'l' => 50, 'c' => 100, 'd' => 500, 'm' => 1000, _ => 0 };
            if (value == 0) return null;
            sum += value > last ? value-2*last : value;
            last = value;
        }
        return sum == 0 ? null : sum;
    }
}
