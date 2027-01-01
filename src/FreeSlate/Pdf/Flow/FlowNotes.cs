using System.Globalization;
using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

/// <summary>17.11. A note at the bottom of a page or at the end of the document.</summary>
/// <param name="sign">The number or the mark that leads to it.</param>
sealed class FlowNote(FlowSheet sheet,string sign)
{
    internal readonly FlowSheet Sheet = sheet;
    internal readonly string Sign = sign;
    internal readonly List<FlowItem> Items = [];
    /// <summary>Its number in the new document, from one, and whether a program that counts the notes would give it another sign.</summary>
    internal int Number;
    internal bool Odd;
    /// <summary>Whether its own sign stands on the line like its other letters.</summary>
    internal bool Plain;
    /// <summary>Whether it stands at the end of the document.</summary>
    internal bool Ends;
}

sealed partial class FlowDocument
{
    /// <summary>The notes in the order in which the text leads to them.</summary>
    internal readonly List<FlowNote> Notes = [];

    IEnumerable<FlowPassage> Noted => Notes.Concat(Endnotes).SelectMany(n => Within(n.Items));

    /// <summary>17.11.19. Whether each page counts its notes anew.</summary>
    internal bool Restarts { get; private set; }

    /// <summary>The number of the first note.</summary>
    internal int FirstNote { get; private set; } = 1;

    /// <summary>Where the text of a page has to end because of the notes below it.</summary>
    readonly Dictionary<FlowSheet,double> floors = [], lines = [];

    /// <summary>The lines above notes.</summary>
    readonly HashSet<FlowMark> noting = new(ReferenceEqualityComparer.Instance);

    /// <summary>The looks of a sign that leads to a note.</summary>
    [GeneratedRegex(@"\d{1,3}|\p{Ll}{1,2}|[*\u2020\u2021\u00a7\u00b6]{1,4}",RegexOptions.CultureInvariant)]
    private static partial Regex Signs();
    [GeneratedRegex(@"^\s*(\(?(\d{1,3}|[*\u2020\u2021\u00a7\u00b6]{1,4})[.):]?)(?=\s)",RegexOptions.CultureInvariant)]
    private static partial Regex Signed();

    readonly record struct NoteSign(FlowText Text,int Start,int End,string Said);

    // A line that could stand above notes: it is alone, and not a side of something.
    static bool Parts(FlowSheet sheet,FlowRule rule) => rule.Across && !rule.Used && rule.Width < 1.6 && rule.To-rule.From > 24 && rule.At > .2*sheet.Height &&
        !sheet.Rules.Exists(r => r != rule && r.Box.X < rule.Box.R+1.5 && r.Box.R > rule.Box.X-1.5 && r.Box.Y < rule.Box.T+1.5 && r.Box.T > rule.Box.Y-1.5);

    // Lines of notes can look alike on several pages, for example those that name the same book. They follow a line of two inches closely, and no footer does.
    void FreeNotes()
    {
        // They can stand at the same place on each page.
        if (Fixed) return;
        var freed = new HashSet<string>();
        foreach (var sheet in Sheets)
            foreach (var rule in sheet.Rules.Where(r => Math.Abs(r.To-r.From-144) < 1.5 && Parts(sheet,r)))
            {
                double end = rule.At;
                foreach (var text in sheet.Texts.Where(t => t.Flat && t.Box.Y > rule.At-1 && t.Box.X < rule.To+72 && t.Box.R > rule.From-72).OrderBy(t => t.Box.Y))
                {
                    if (text.Box.Y-end > 1.3*text.Look.Size) break;
                    if (end == rule.At && Own(text,true) == null) break;
                    noting.Add(rule.Mark);
                    end = Math.Max(end,text.Box.T);
                    if (!text.Known.Running) continue;
                    text.Known.Running = false;
                    freed.Add(Said(text));
                }
            }
        if (freed.Count != 0)
            foreach (var text in Sheets.SelectMany(s => s.Texts))
                if (text.Known.Running && freed.Contains(Said(text))) text.Known.Running = false;

        static string Said(FlowText text) => string.Concat(text.Text.Where(c => !char.IsDigit(c)));
    }

    // Small texts below a short line, or at least at the bottom of a page, that begin with a sign which also stands raised in the text above them.
    void FindNotes(Dictionary<FlowSheet,List<Thing>> things)
    {
        // Where everything keeps its place, all texts stand in boxes, and no note can belong to one of those.
        if (Fixed) return;
        double usual = Sheets.SelectMany(s => s.Texts).Where(t => !t.Known.Running).GroupBy(t => t.Look.Size).MaxBy(g => g.Sum(t => t.Text.Length))?.Key ?? 0;
        FlowNote? last = null;
        int before = -2;
        for (int i = 0; i < Sheets.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var (sheet,own) = (Sheets[i],things[Sheets[i]]);
            double? gutter = null;
            foreach (var (rule,under) in Regions(sheet,own,usual,out gutter))
            {
                var items = Stacked(under);
                if (items == null) continue;
                var above = Raised(sheet,under);
                // Everything has to fit before anything is taken from the page.
                var plan = new List<(FlowPassage Item,NoteSign? Lead,string Sign,int End,bool Plain)>();
                bool fits = true;
                foreach (var item in items)
                {
                    if (Own(item.First,rule != null) is not var (sign,end,plain)) plan.Add((item,null,"",0,false));
                    else if (above.FindIndex(a => a.Said == sign) is var at && at >= 0)
                    {
                        plan.Add((item,above[at],sign,end,plain));
                        above.RemoveAt(at);
                    }
                    else if (plan.Count == 0) fits = false;
                    else plan.Add((item,null,"",0,false));
                }
                if (!fits || plan.Count == 0) continue;
                // One that goes on from the page before has the same letters as there.
                if (plan[0].Lead == null && (rule == null || before != i-1 || last!.Items[^1] is not FlowPassage above1 || above1.Look.Font != plan[0].Item.Look.Font || Math.Abs(above1.Look.Size-plan[0].Item.Look.Size) > .3)) continue;
                foreach (var (item,lead,sign,end,plain) in plan)
                {
                    if (lead is { } from)
                    {
                        last = new(sheet,sign) { Plain = plain };
                        from.Text.Notes.Add((from.Start,from.End,last,false));
                        item.First.Notes.Add((0,end,last,true));
                        last.Items.Add(item);
                        Notes.Add(last);
                    }
                    else if (last!.Items[^1] is FlowPassage open && open.LastSheet != sheet && Continues(open,item,Room(sheet,gutter,item))) open.Continue(item);
                    else last.Items.Add(item);
                }
                before = i;
                foreach (var thing in under) own.Remove(thing);
                if (rule != null)
                {
                    rule.Used = rule.Mark.Used = true;
                    lines.TryAdd(sheet,rule.At);
                }
                floors[sheet] = Math.Min(floors.GetValueOrDefault(sheet,double.MaxValue),rule?.At-.5*usual ?? under.Min(t => t.Box.Y)-usual);
            }
        }
    }

    // The edges of what stands on the same side of the gutter between two columns.
    static (double Left,double Right) Room(FlowSheet sheet,double? gutter,FlowItem item)
    {
        var texts = sheet.Texts.Where(t => t.Flat && !t.Known.Running && (gutter is not double at || t.Box.X < at == item.Box.X < at)).ToArray();
        return texts.Length == 0 ? (item.Box.X,item.Box.R) : (texts.Min(t => t.Box.X),texts.Max(t => t.Box.R));
    }

    // Where notes could stand: in each column what is below the last line of its kind.
    IEnumerable<(FlowRule? Rule,List<Thing> Under)> Regions(FlowSheet sheet,List<Thing> things,double usual,out double? gutter)
    {
        var result = new List<(FlowRule?,List<Thing>)>();
        double? parted = gutter = Gutter(things);
        foreach (bool left in parted == null ? new[] { true } : [true,false])
        {
            var own = things.FindAll(t => parted is not double at || t.Middle < at == left);
            bool Small(Thing thing) => thing.Text is { Flat:true } text && text.Look.Size <= usual+.1;
            FlowRule? found = null;
            List<Thing> under = [];
            foreach (var rule in sheet.Rules.Where(r => Parts(sheet,r) && (parted is not double at || (r.From+r.To)/2 < at == left)).OrderByDescending(r => r.At))
            {
                // It begins where the text begins, or goes from edge to edge.
                var below = own.FindAll(t => t.Box.Y > rule.At-1);
                if (below.Count == 0) continue;
                if (!below.TrueForAll(Small)) break;
                if (own.Count == below.Count || below.Min(t => t.Box.Y)-rule.At > 3*usual || Math.Min(Math.Abs(rule.From-below.Min(t => t.Box.X)),Math.Abs(rule.To-below.Max(t => t.Box.R))) > (Math.Abs(rule.To-rule.From-144) < 1.5 ? 48 : 24)) continue;
                (found,under) = (rule,below);
                break;
            }
            if (found == null)
            {
                // Without a line their letters are smaller than the others.
                foreach (var thing in own.OrderByDescending(t => t.Box.Y))
                {
                    if (!Small(thing) || thing.Text!.Look.Size > .93*usual) break;
                    under.Add(thing);
                }
                while (under.Count != 0 && Own(under.MinBy(t => t.Box.Y).Text!,false) == null) under.Remove(under.MinBy(t => t.Box.Y));
                if (under.Count == own.Count) under.Clear();
            }
            if (under.Count != 0) result.Add((found,under));
        }
        return result;
    }

    // Notes stand below each other, their signs sometimes with some room before their text.
    static List<FlowPassage>? Stacked(List<Thing> things)
    {
        var result = new List<FlowPassage>();
        foreach (var row in Rows(things))
            if (row is [{ Text: { } only }]) result.Add(new(only));
            else if (row is [{ Text: { Rows:1, Text.Length:<6 } sign },{ Text: { } text }] && Level(sign,text))
            {
                var both = new FlowPassage(sign);
                both.Pieces.Add(new(text,0,text.Text.Length,true));
                (both.Look,both.Alignment,both.Box) = (text.Look,text.Source.Alignment,ContentTrace.Union(sign.Box,text.Box));
                result.Add(both);
            }
            else return null;
        return result;
    }

    // The raised signs in the text of a page.
    static List<NoteSign> Raised(FlowSheet sheet,List<Thing> under)
    {
        var notes = under.Select(t => t.Text).ToHashSet();
        var result = new List<NoteSign>();
        foreach (var text in sheet.Texts)
        {
            if (text.Known.Running || notes.Contains(text)) continue;
            foreach (var run in text.Runs)
            {
                if (run.Look.Script != 1) continue;
                // "10 m²"
                if (run.Start > 0 && text.Text[run.Start-1] == 'm' && (run.Start < 2 || !char.IsLetter(text.Text[run.Start-2]) || run.Start < 3 || !char.IsLetter(text.Text[run.Start-3])) && text.Text[run.Start..run.End] is "2" or "3") continue;
                foreach (var match in Signs().Matches(text.Text[run.Start..run.End]).Cast<Match>())
                    if (!text.Notes.Exists(n => n.Start < run.Start+match.Index+match.Length && n.End > run.Start+match.Index)) result.Add(new(text,run.Start+match.Index,run.Start+match.Index+match.Length,match.Value));
            }
        }
        return result;
    }

    // The sign with which a note begins.
    static (string Sign,int End,bool Plain)? Own(FlowText text,bool ruled)
    {
        if (text.Runs.Count == 0) return null;
        var run = text.Runs[0];
        if (run.Look.Script == 1 && Signs().Match(text.Text[..run.End]) is { Success:true } match && match.Length >= text.Text.AsSpan(0,run.End).Trim().Length-2) return (match.Value,text.Text.AsSpan(0,run.End).TrimEnd().Length,false);
        if (!ruled || Signed().Match(text.Text+" ") is not { Success:true } plain) return null;
        return (plain.Groups[2].Value,plain.Groups[1].Index+plain.Groups[1].Length,true);
    }

    // The numbers that a program gives them which counts them by itself.
    void CountNotes()
    {
        if (Notes.Count == 0 && Endnotes.Count == 0) return;
        var texts = Sections.SelectMany(s => Within(s.Items,boxes:false)).SelectMany(p => p.Pieces).Select(p => p.Text).ToArray();
        foreach (var notes in new[] { Notes,Endnotes })
        {
            FlowNote[] all = [.. notes];
            notes.Clear();
            notes.AddRange(texts.SelectMany(t => t.Notes.Where(n => !n.Own && all.Contains(n.Note)).OrderBy(n => n.Start)).Select(n => n.Note));
            // Word loses one whose sign stands in a box, a drawing or a header. It belongs to the text beside that.
            var rest = all.Except(notes).ToArray();
            if (rest.Length != 0)
                foreach (var text in Sheets.SelectMany(s => s.Texts.Concat(s.Laid.SelectMany(l => l.Texts))).Except(texts)) text.Notes.RemoveAll(n => !n.Own && rest.Contains(n.Note));
            foreach (var note in rest)
            {
                int at = Sheets.IndexOf(note.Sheet);
                if ((texts.LastOrDefault(t => Sheets.IndexOf(t.Sheet) <= at) ?? texts.FirstOrDefault()) is { } home)
                {
                    home.Notes.Add((home.Text.Length,home.Text.Length,note,false));
                    notes.Add(note);
                    continue;
                }
                // Nothing leads to it.
                foreach (var passage in Within(note.Items)) passage.First.Notes.Clear();
                Sections[^1].Items.AddRange(note.Items);
            }
        }
        CountEndnotes();
        if (Notes.Count == 0) return;
        for (int i = 0; i < Notes.Count; i++) Notes[i].Number = i+1;
        var numbers = Notes.ConvertAll(n => int.TryParse(n.Sign,NumberStyles.None,CultureInfo.InvariantCulture,out int v) ? v : 0);
        var pages = Notes.GroupBy(n => n.Sheet).ToArray();
        Restarts = pages.Length > 1 && pages.Count(p => p.First().Sign == "1") > .7*pages.Length;
        FirstNote = numbers[0] > 0 ? numbers[0] : 1;
        int next = FirstNote;
        FlowSheet? sheet = null;
        for (int i = 0; i < Notes.Count; i++)
        {
            if (Restarts && Notes[i].Sheet != sheet) next = 1;
            sheet = Notes[i].Sheet;
            // One with a sign of its own is not counted.
            Notes[i].Odd = numbers[i] != next;
            if (!Notes[i].Odd) next++;
        }
    }

    /// <summary>How far the first note of a page is from the line above it, beyond what this line takes by itself.</summary>
    internal double NoteSpace { get; private set; }

    void MeasureNotes()
    {
        if (Notes.Count == 0 && Endnotes.Count == 0) return;
        var homes = new Dictionary<FlowNote,FlowSection>(ReferenceEqualityComparer.Instance);
        foreach (var section in Sections)
            foreach (var note in Within(section.Items).SelectMany(p => p.Pieces).SelectMany(p => p.Text.Notes)) homes.TryAdd(note.Note,section);
        // They are as wide as the column of the text that leads to them, or as that of the last text.
        foreach (var note in Endnotes) homes[note] = Sections[^1];
        foreach (var note in Notes.Concat(Endnotes))
            if (homes.TryGetValue(note,out var home))
                foreach (var item in note.Items) Measure(item,home.Columns.MinBy(c => Math.Abs(c.Left-item.Box.X)));
    }

    // Notes end where the text of a page can end at most.
    void EndNotes()
    {
        if (!Styles.TryGetValue("FootnoteText",out var style)) return;
        // What is between two notes also follows the last one.
        style.After = Usual([.. Notes.Zip(Notes.Skip(1)).Where(n => n.First.Items[^1].LastSheet == n.Second.Sheet && n.Second.Items[0].Top > n.First.Items[^1].Top).Select(n => Math.Max(0,n.Second.Items[0].Top-n.First.Items[^1].Bottom))]);
        foreach (var group in Sections.GroupBy(s => (s.Top,s.Bottom,Math.Round(s.Width),Math.Round(s.Height))))
        {
            var sheets = group.SelectMany(s => s.Items).SelectMany(i => new[] { i.Sheet,i.LastSheet }).ToHashSet();
            var ends = Notes.Where(n => sheets.Contains(n.Sheet)).GroupBy(n => n.Sheet).Select(g => g.SelectMany(n => n.Items).Where(i => i.LastSheet == g.Key).Max(i => (double?)i.Bottom)).OfType<double>().ToArray();
            if (ends.Length == 0) continue;
            double end = ends.MaxBy(e => ends.Count(o => Math.Abs(o-e) < 1)), lowest = group.Max(s => s.Lowest);
            // Text that goes farther down shows that they have some room below them.
            if (lowest-end is var more && more > style.After && more < 24) style.After = Math.Ceiling(more+1);
            foreach (var section in group) section.Bottom = Math.Max(end+style.After,lowest+1);
        }
    }

    // The notes of each page as they stand below each other.
    void SpaceNotes()
    {
        var gaps = new List<double>();
        foreach (var page in Notes.GroupBy(n => n.Sheet))
        {
            var items = page.SelectMany(n => n.Items).Where(i => i.Sheet == page.Key).OrderBy(i => i.Top).ToList();
            Space(items,items[0].Top);
            if (lines.TryGetValue(page.Key,out double at)) gaps.Add(items[0].Top-at-Natural(Normal.Look)/2);
        }
        if (gaps.Count != 0) NoteSpace = Math.Max(0,gaps.Order().ElementAt(gaps.Count/2));
        if (Endnotes.Count != 0) Space([.. Endnotes.SelectMany(n => n.Items)],Endnotes[0].Items[0].Top);
        if (EndLine != null) EndSpace = Math.Max(0,EndSpace-Natural(Normal.Look)/2);
        // Two lines of a point each are above them then.
        else if (EndOpens) EndSpace = Math.Max(0,Endnotes[0].Items[0].Top-Sections[^1].Top-2);
    }

    // How far down the text of a page can go.
    double Floor(FlowSection section,FlowSheet sheet) => Math.Min(section.Bottom,floors.GetValueOrDefault(sheet,double.MaxValue));

    // How much room the notes need to which the first lines of a paragraph lead.
    static double Noting(FlowPassage passage)
    {
        var text = passage.First;
        return text.Notes.Where(n => !n.Own && n.Start*text.Rows <= 2*text.Text.Length).Sum(n => n.Note.Items.Sum(i => i.Box.T-i.Box.Y));
    }
}
