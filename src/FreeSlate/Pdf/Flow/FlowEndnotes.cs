using System.Globalization;
using FreeSlate.Docx;

namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>17.11.2. The notes at the end of the document, in the order in which the text leads to them.</summary>
    internal readonly List<FlowNote> Endnotes = [];

    /// <summary>17.11.17, 17.11.20. In which way they are counted, and the number of the first one.</summary>
    internal (string Kind,int First) Ending { get; private set; } = ("lowerRoman",1);

    /// <summary>How far the first one is from the line above it, beyond what this line takes by itself.</summary>
    internal double EndSpace { get; private set; }

    /// <summary>Where the line above the first one stands, or nothing if there is none.</summary>
    internal double? EndLine { get; private set; }

    /// <summary>Whether they begin a page.</summary>
    internal bool EndOpens { get; private set; }

    // Word draws a line of two inches behind the text, with the notes below it, which can go on on other pages. Other programs begin a page with them. They
    // begin with a raised sign that stands raised in the text as well, in the same order.
    void FindEndnotes(Dictionary<FlowSheet,List<Thing>> things)
    {
        // Where everything keeps its place, no note can belong to a text in a box.
        if (Fixed) return;
        for (int first = Sheets.Count-1; first >= 0 && first > Sheets.Count-200; first--)
        {
            token.ThrowIfCancellationRequested();
            var (sheet,own) = (Sheets[first],things[Sheets[first]]);
            if (own.Count == 0) continue;
            foreach (var rule in sheet.Rules.Where(r => r.Across && !r.Used && r.Width < 1.6 && Math.Abs(r.To-r.From-144) < 1.5).OrderByDescending(r => r.At))
                if (own.FindAll(t => t.Box.Y > rule.At-1) is { Count:>0 } below && own.TrueForAll(t => t.Box.Y > rule.At-1 || t.Box.T < rule.At+3) && Take(first,rule,below)) return;
            // They can have a heading.
            Thing[] sorted = [.. own.OrderBy(t => t.Box.Y).ThenBy(t => t.Box.X)];
            int heads = Array.FindIndex(sorted,t => t.Text is { } text && Own(text,false) != null);
            if (heads is >= 0 and < 3 && sorted[..heads].All(t => t.Text is { Rows:1, Text.Length:<60 }) && Take(first,null,[.. sorted[heads..]]))
            {
                EndOpens = heads == 0 && first > 0;
                return;
            }
            // What begins with something else can be another paragraph of a note from the page before.
            if (heads != 0 && own.Exists(t => t.Text == null)) return;
        }

        bool Take(int from,FlowRule? rule,List<Thing> below)
        {
            var items = new List<FlowPassage>();
            for (int i = from; i < Sheets.Count; i++)
            {
                if (Stacked(i == from ? below : things[Sheets[i]]) is not { } part) return false;
                items.AddRange(part);
            }
            if (items.Count == 0 || Own(items[0].First,rule != null) == null) return false;
            var leads = new List<NoteSign>();
            for (int i = 0; i <= from; i++) leads.AddRange(Raised(Sheets[i],i == from ? below : []));
            // Everything has to fit before anything is taken from the pages.
            var plan = new List<(FlowPassage Item,NoteSign? Lead,string Sign,int End,bool Plain)>();
            int next = 0;
            foreach (var item in items)
                if (Own(item.First,rule != null) is var (sign,end,plain) && leads.FindIndex(next,l => l.Said == sign) is >= 0 and var at)
                {
                    plan.Add((item,leads[at],sign,end,plain));
                    next = at+1;
                }
                // Another paragraph of a note looks like it.
                else if (plan.Count == 0 || item.Look.Font != plan[^1].Item.Look.Font || Math.Abs(item.Look.Size-plan[^1].Item.Look.Size) > .3) return false;
                else plan.Add((item,null,"",0,false));
            int count = plan.Count(p => p.Lead != null);
            if (rule == null && (count < 2 || next < .8*leads.Count) || count < .2*plan.Count) return false;
            // Notes at the bottom of the last page belong to this page if its text leads to all of them.
            var near = Raised(Sheets[from],below).Select(l => l.Said).ToHashSet();
            if (rule == null && plan.Exists(p => p.Lead != null && near.Contains(p.Sign))) return false;
            if (rule != null && plan.TrueForAll(p => p.Lead == null || p.Item.Sheet != Sheets[from] || near.Contains(p.Sign)))
            {
                var above = things[Sheets[from]].Except(below).ToArray();
                double tail = above.Select(t => t.Box.T).DefaultIfEmpty().Max(), room = 3*items[0].Look.Size;
                double floor = Sheets.Count > 1 ? Sheets.SelectMany(s => s.Texts).Where(t => !t.Known.Running).Max(t => t.Box.T) : Sheets[from].Height-1.5*above.Select(t => t.Box.Y).DefaultIfEmpty(72).Min();
                if (from < Sheets.Count-1 ? rule.At-tail > room : below.Max(t => t.Box.T) > floor-room) return false;
            }
            foreach (var (item,lead,sign,end,plain) in plan)
            {
                if (lead is { } leading)
                {
                    var note = new FlowNote(item.Sheet,sign) { Plain = plain, Ends = true };
                    leading.Text.Notes.Add((leading.Start,leading.End,note,false));
                    item.First.Notes.Add((0,end,note,true));
                    note.Items.Add(item);
                    Endnotes.Add(note);
                }
                else if (Endnotes[^1].Items[^1] is FlowPassage open && open.LastSheet != item.Sheet && Continues(open,item,Room(item.Sheet,null,item))) open.Continue(item);
                else Endnotes[^1].Items.Add(item);
            }
            if (rule != null)
            {
                rule.Used = rule.Mark.Used = true;
                (EndLine,EndSpace) = (rule.At,items[0].Box.Y-rule.At);
            }
            foreach (var thing in below.ToArray()) things[Sheets[from]].Remove(thing);
            if (things[Sheets[from]].Count == 0) ending.Add(Sheets[from]);
            for (int i = from+1; i < Sheets.Count; i++)
            {
                // The line above the rest of a note goes from edge to edge.
                double top = things[Sheets[i]].Count == 0 ? 0 : things[Sheets[i]].Min(t => t.Box.Y);
                foreach (var line in Sheets[i].Rules.Where(r => r.Across && r.Width < 1.6 && r.To-r.From > 140 && r.At < top && r.At > top-36)) line.Used = line.Mark.Used = true;
                things[Sheets[i]].Clear();
                ending.Add(Sheets[i]);
            }
            return true;
        }
    }

    // The pages on which nothing but such notes stand.
    readonly HashSet<FlowSheet> ending = [];

    // The way of counting that most of their signs agree with.
    void CountEndnotes()
    {
        if (Endnotes.Count == 0) return;
        for (int i = 0; i < Endnotes.Count; i++) Endnotes[i].Number = i+1;
        int first = int.TryParse(Endnotes[0].Sign,NumberStyles.None,CultureInfo.InvariantCulture,out int known) && known > 0 ? known : 1;
        (string Kind,int First)[] ways = [("lowerRoman",1),("decimal",first),("lowerLetter",1),("upperRoman",1),("upperLetter",1),("chicago",1)];
        Ending = ways.MaxBy(w => Endnotes.Count(n => n.Sign == NumberText.Format(n.Number+w.First-1,w.Kind)));
        int next = Ending.First;
        foreach (var note in Endnotes)
        {
            // One with a sign of its own is not counted.
            note.Odd = note.Sign != NumberText.Format(next,Ending.Kind);
            if (!note.Odd) next++;
        }
    }
}
