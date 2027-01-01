using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

/// <summary>A named style: what all of its paragraphs have in common.</summary>
sealed class FlowStyle(string id,string name,FlowLook look)
{
    internal readonly string Id = id, Name = name;
    internal readonly FlowLook Look = look;
    internal PdfTextAlignment Alignment;
    internal double Factor = 1, Before, After, Left, Indent;
    internal double? Exact;
    /// <summary>The level of a heading, from one.</summary>
    internal int? Level;
    internal bool KeepsNext;
}

sealed partial class FlowDocument
{
    /// <summary>The styles by their ids, without those for which others stand.</summary>
    internal readonly Dictionary<string,FlowStyle> Styles = [];
    /// <summary>The style of most of the text, and what is left of it in tables.</summary>
    internal FlowStyle Normal = null!, Cell = null!;

    // What most of the text looks like, and which paragraphs have a style of their own.
    void Style()
    {
        FlowPassage[] body = [.. Sections.SelectMany(s => s.Items).OfType<FlowPassage>()], passages = [.. Passages], marginal = [.. Marginal], noted = [.. Noted];
        FlowPassage[] boxed = [.. Boxed(Sections.SelectMany(s => s.Items))], cells = [.. passages.Except(body).Except(boxed)];
        var common = Usual(passages) ?? Usual(marginal) ?? new("Arial",11,0,false,false);
        foreach (var passage in passages.Concat(marginal).Concat(noted)) Lines(passage);
        Normal = Styles["Normal"] = new("Normal","Normal",common);
        Cell = new("Normal","Normal",common);
        var plain = body.Where(p => p.Look == common).ToArray();
        Set(Normal,plain.Length != 0 ? plain : body.Length != 0 ? body : boxed);
        Set(Cell,cells);
        Normal.Alignment = (body.Length != 0 ? plain : boxed).Where(p => p.Main.Rows > 1).GroupBy(p => p.Alignment).MaxBy(g => g.Sum(p => p.Main.Rows))?.Key ?? PdfTextAlignment.Left;
        foreach (var passage in body.Concat(boxed)) passage.Style = Normal;
        foreach (var passage in cells) passage.Style = Cell;
        Headings(body);
        foreach (var group in Contents.SelectMany(c => c.Entries).GroupBy(e => e.Value))
        {
            FlowPassage[] own = [.. group.Select(e => e.Key)];
            var style = Styles["TOC"+group.Key] = new("TOC"+group.Key,"toc "+group.Key,own.GroupBy(p => p.Look).MaxBy(g => g.Count())!.Key) { Factor = Normal.Factor, Exact = Normal.Exact };
            foreach (var passage in own) passage.Style = style;
        }
        foreach (var margin in new[] { true,false })
        {
            FlowPassage[] own = [.. Sections.SelectMany(s => new[] { s.First, s.Even, s.Usual }).OfType<Margins>().Distinct().SelectMany(m => Within((margin ? m.Above : m.Below).Items))];
            if (own.Length == 0) continue;
            var style = Styles[margin ? "Header" : "Footer"] = new(margin ? "Header" : "Footer",margin ? "header" : "footer",Usual(own) ?? common);
            Set(style,own);
            foreach (var passage in own) passage.Style = style;
        }
        foreach (bool ends in new[] { false,true })
        {
            FlowPassage[] own = [.. (ends ? Endnotes : Notes).SelectMany(n => Within(n.Items))];
            if (own.Length == 0) continue;
            string id = ends ? "EndnoteText" : "FootnoteText";
            var style = Styles[id] = new(id,ends ? "endnote text" : "footnote text",Usual(own) ?? common);
            Set(style,own);
            foreach (var passage in own) passage.Style = style;
        }
        foreach (var passage in passages.Concat(marginal).Concat(noted))
        {
            if (passage.Exact == null && passage.Factor == null)
            {
                // A single line does not tell how far it would be from the next one.
                if (passage.Style.Exact is double exact && !Letters.Known(passage.Look.Font)) passage.Exact = Math.Round(exact*passage.Look.Size/passage.Style.Look.Size*20)/20;
                else passage.Factor = passage.Style.Factor;
            }
            else if (passage.Factor is double factor && Math.Abs(factor-passage.Style.Factor) <= .02) passage.Factor = passage.Style.Factor;
            else if (passage.Exact is double own && passage.Style.Exact is double other && Math.Abs(own-other) <= .1) passage.Exact = other;
        }

        static FlowLook? Usual(IEnumerable<FlowPassage> passages) =>
            passages.SelectMany(p => p.Pieces).SelectMany(p => p.Text.Runs.Select(r => (Look:new FlowLook(r.Look.Font,r.Look.Size,r.Look.Color,false,false),Length:r.End-r.Start))).GroupBy(r => r.Look).MaxBy(g => g.Sum(r => r.Length))?.Key;

        // The distance that most of its lines have.
        static void Set(FlowStyle style,FlowPassage[] passages)
        {
            double exact = passages.Sum(p => p.Exact != null ? p.Main.Rows-1 : 0), factor = passages.Sum(p => p.Factor != null ? p.Main.Rows-1 : 0);
            if (exact > factor) style.Exact = passages.Where(p => p.Exact != null).GroupBy(p => Math.Round(p.Exact!.Value*5)).MaxBy(g => g.Sum(p => p.Main.Rows))!.Average(p => p.Exact!.Value) is var points ? Math.Round(points*20)/20 : null;
            double own = passages.Where(p => p.Factor != null).GroupBy(p => Math.Round(p.Factor!.Value*24)).MaxBy(g => g.Sum(p => p.Main.Rows))?.Average(p => p.Factor!.Value) ?? 1;
            // The values that programs offer.
            foreach (double usual in new[] { 1,259/240d,1.15,1.5,2 })
                if (Math.Abs(own-usual) < .006) own = usual;
            style.Factor = Math.Round(own*240)/240;
        }
    }

    // How far the lines are from each other, compared with what the font wants.
    void Lines(FlowPassage passage)
    {
        double way = 0, natural = 0, whole = 0;
        foreach (var piece in passage.Pieces)
        {
            var lines = piece.Text.Source.Lines;
            for (int i = 0; i+1 < lines.Count; i++)
            {
                var (above,below) = Letters.Height(passage.Look.Font,passage.Look.Bold,passage.Look.Italic);
                int rows = 1+piece.Text.Empty(i);
                // A line with a formula is as high as this.
                if (lines[i].Drop+lines[i+1].Rise > 0) continue;
                way += lines[i].Level-lines[i+1].Level;
                natural += rows*(above+below)*passage.Look.Size;
                whole += rows;
            }
        }
        if (whole == 0 || !passage.Main.Flat) return;
        passage.Step = way/whole;
        double factor = way/natural;
        if (factor > .7 && Letters.Known(passage.Look.Font)) passage.Factor = factor;
        else passage.Exact = passage.Step;
    }

    [GeneratedRegex(@"^(\d{1,3}(?:\.\d{1,3}){0,5})\.?\s",RegexOptions.CultureInvariant)]
    private static partial Regex Numbering();

    // Titles and headings: as tags or bookmarks say, otherwise as their looks tell.
    void Headings(FlowPassage[] body)
    {
        var levels = Tagged() ?? Further(Marked() ?? Listed()) ?? Seen();
        // The largest text on the first page is what the document is called, if there is no other like it.
        if (!levels.ContainsValue(0) && body.Where(p => p.Sheet == Sheets[0] && Said(p) && p.Look.Size > 1.2*Normal.Look.Size).MaxBy(p => p.Look.Size) is { } title && !levels.ContainsKey(title) && title.Main.Rows < 5 &&
            !body.Any(p => p != title && p.Look.Size > .95*title.Look.Size && Said(p))) levels[title] = 0;
        foreach (var group in levels.GroupBy(l => l.Value).OrderBy(g => g.Key))
        {
            string id = group.Key == 0 ? "Title" : "Heading"+group.Key, name = group.Key == 0 ? "Title" : "heading "+group.Key;
            var own = group.Select(g => g.Key).ToArray();
            var look = own.GroupBy(p => p.Look).MaxBy(g => g.Count())!.Key;
            var style = Styles[id] = new(id,name,look) { Level = group.Key == 0 ? null : group.Key, KeepsNext = group.Key != 0, Alignment = own.Where(p => p.Main.Rows > 1).GroupBy(p => p.Alignment).MaxBy(g => g.Count())?.Key ?? PdfTextAlignment.Left };
            var alike = own.Where(p => p.Look == look && p.Factor != null).Select(p => p.Factor!.Value).Order().ToArray();
            style.Factor = alike.Length != 0 ? Math.Round(alike[alike.Length/2]*240)/240 : Normal.Factor;
            foreach (var passage in own) passage.Style = style;
        }

        // 14.8.4.3.
        Dictionary<FlowPassage,int>? Tagged()
        {
            var found = new Dictionary<FlowPassage,int>(ReferenceEqualityComparer.Instance);
            foreach (var passage in body)
                if (passage.First.Role is { } role && Said(passage))
                    if (role == "Title") found[passage] = 0;
                    else if (role.Length is 2 or 3 && role[0] == 'H' && int.TryParse(role.AsSpan(1),out int level) && level is > 0 and < 10) found[passage] = level;
            return found.Count == 0 ? null : found;
        }

        // 12.3.3. Bookmarks usually have the words of the headings to which they lead.
        Dictionary<FlowPassage,int>? Marked()
        {
            var found = new Dictionary<FlowPassage,int>(ReferenceEqualityComparer.Instance);
            var places = body.Where(p => p.Main.Rows < 5 && Said(p)).ToLookup(p => Words(p.Text));
            int all = 0;
            foreach (var bookmark in Document.Bookmarks)
                if (bookmark.Page is int page && bookmark.Level < 9 && Sheets.Exists(s => s.Number == page))
                {
                    all++;
                    if (places[Words(bookmark.Title)].FirstOrDefault(p => p.Sheet.Number == page && !found.ContainsKey(p)) is { } passage) found[passage] = bookmark.Level+1;
                }
            return found.Count > 1 && 2*found.Count >= all ? found : null;
        }

        // 17.16.5.68. What a table of contents names.
        Dictionary<FlowPassage,int>? Listed()
        {
            if (Contents.Count == 0) return null;
            var found = new Dictionary<FlowPassage,int>(ReferenceEqualityComparer.Instance);
            foreach (var (heading,level) in Contents.SelectMany(c => c.Headings)) found.TryAdd(heading,level);
            return found;
        }

        // Bookmarks and tables of contents often leave some out. What looks like a heading and has the number 9.2.1 is one if others have such numbers.
        Dictionary<FlowPassage,int>? Further(Dictionary<FlowPassage,int>? found)
        {
            if (found == null) return null;
            var numbers = found.Where(f => Number(f.Key) != null).ToDictionary(f => f.Key,f => Number(f.Key)!);
            if (numbers.Count < 2 || !numbers.Values.Any(n => n.Contains('.'))) return found;
            // Entries that all begin at the same place tell their levels by their numbers.
            if (found.Values.Distinct().Count() == 1)
                foreach (var (passage,number) in numbers) found[passage] = Math.Min(9,1+number.Count('.'));
            int above = numbers.GroupBy(n => found[n.Key]-n.Value.Count('.')).MaxBy(g => g.Count())!.Key;
            var (known,looks) = (numbers.Values.Select(n => n.Split('.')[0]).ToHashSet(),numbers.Where(n => !n.Value.Contains('.')).Select(n => n.Key.Look).ToHashSet());
            foreach (var passage in Seen().Keys)
                // The number of a chapter alone could be that of a list.
                if (!found.ContainsKey(passage) && Number(passage) is { } number && (number.Contains('.') || known.Contains(number) || looks.Contains(passage.Look))) found[passage] = Math.Clamp(above+number.Count('.'),1,9);
            return found;

            static string? Number(FlowPassage passage) => Numbering().Match(passage.Text+" ") is { Success:true } match ? match.Groups[1].Value : null;
        }

        // Short paragraphs with larger or bolder letters than the text that follows them.
        Dictionary<FlowPassage,int> Seen()
        {
            var found = new Dictionary<FlowPassage,int>(ReferenceEqualityComparer.Instance);
            var groups = new Dictionary<FlowLook,List<(FlowPassage Passage,bool Leads)>>();
            foreach (var section in Sections)
                for (int i = 0; i < section.Items.Count; i++)
                {
                    if (section.Items[i] is not FlowPassage passage || !Heads(passage)) continue;
                    var next = i+1 < section.Items.Count ? section.Items[i+1] : null;
                    bool leads = next is FlowPassage other ? other.Look != passage.Look && other.Look.Size <= passage.Look.Size : next != null;
                    if (!groups.TryGetValue(passage.Look,out var own)) groups[passage.Look] = own = [];
                    own.Add((passage,leads));
                }
            var kept = groups.Where(g => 2*g.Value.Count(p => p.Leads) >= g.Value.Count && (g.Value.Count > 1 || g.Key.Size > 1.08*Normal.Look.Size)).OrderByDescending(g => g.Key.Size).ThenByDescending(g => g.Key.Bold).ThenBy(g => g.Key.Italic)
                .ThenBy(g => Array.IndexOf(body,g.Value[0].Passage)).ToList();
            // The largest one on the first page, if there is no other like it, is what the document is called.
            if (kept.Count > 1 && kept[0].Value is [var (title,_)] && title.Sheet == Sheets[0] && title.Look.Size > 1.2*Normal.Look.Size && !Numbering().IsMatch(title.Text+" "))
            {
                found[title] = 0;
                kept.RemoveAt(0);
            }
            int level = 0;
            foreach (var (_,own) in kept)
            {
                // Numbers like 2.3.1 tell the level by themselves.
                var depths = own.Select(p => Numbering().Match(p.Passage.Text+" ")).Where(m => m.Success).Select(m => m.Groups[1].Value.Count('.')+1).ToArray();
                int depth = depths.Length > 1 && 2*depths.Length > own.Count && depths.GroupBy(d => d).MaxBy(g => g.Count()) is { } most && most.Count() > .8*depths.Length ? most.Key : 0;
                level = Math.Min(depth > 0 ? depth : level+1,6);
                foreach (var (passage,_) in own) found[passage] = level;
            }
            return found;
        }

        bool Heads(FlowPassage passage)
        {
            if (passage.Frame != null || !passage.Main.Flat || passage.Pieces.Count > 2 || passage.Main.Rows > 3 || passage.Stops.Any(s => s.Leader != null)) return false;
            string text = passage.Text.Trim();
            if (text.Length is 0 or > 200 || !Said(passage) || Caption().IsMatch(text)) return false;
            bool larger = passage.Look.Size > 1.08*Normal.Look.Size, bold = passage.Look.Bold && passage.Look.Size > .93*Normal.Look.Size;
            if (!larger && !bold || text[^1] is '.' or ',' or ';' && !larger || text[^1] == ':' && !larger) return false;
            // All of it looks like that, not only most of it.
            return passage.Pieces.SelectMany(p => p.Text.Runs).All(r => r.Look.Bold == passage.Look.Bold && r.Look.Size >= .7*passage.Look.Size);
        }

        static bool Said(FlowPassage passage) => passage.Text.Any(char.IsLetter);
    }

    // The spaces and indents that the paragraphs of a style usually have.
    void Gaps()
    {
        foreach (var group in Sections.SelectMany(s => s.Items).OfType<FlowPassage>().Where(p => p.Entry == null && p.Frame == null && p.First.Flat && p.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify).GroupBy(p => p.Style))
        {
            // One line alone can be anything, for example the last words of an address.
            var known = group.Where(p => group.Key.Level != null || p.Main.Rows > 1 || group.Key.Id.StartsWith("TOC",StringComparison.Ordinal)).ToArray();
            if (known.Length == 0 || group.Key.Id == "ListParagraph") continue;
            var usual = known.GroupBy(p => (Math.Round(p.Left),Math.Round(p.Indent))).MaxBy(g => g.Count())!;
            if (usual.Count() >= .6*known.Length && usual.Key != (0,0)) (group.Key.Left,group.Key.Indent) = (usual.Average(p => p.Left),usual.Average(p => p.Indent));
        }
        var pairs = new List<(FlowPassage Above,FlowPassage Below,double Gap)>();
        foreach (var section in Sections)
            for (int i = 1; i < section.Items.Count; i++)
                if (section.Items[i-1] is FlowPassage { Frame:null } above && section.Items[i] is FlowPassage { Frame:null } below && above.LastSheet == below.Sheet && above.LastColumn == below.Column) pairs.Add((above,below,Math.Max(0,below.Top-above.Bottom)));
        foreach (var style in Styles.Values)
            if (style.Id is not ("Header" or "Footer" or "FootnoteText" or "EndnoteText"))
            {
                bool heading = style.Level != null || style.Id == "Title";
                style.After = Usual([.. pairs.Where(p => p.Above.Style == style && (heading ? p.Below.Style != style : p.Below.Style == style)).Select(p => p.Gap)]);
                if (heading) style.Before = Usual([.. pairs.Where(p => p.Below.Style == style && p.Above.Style != style).Select(p => p.Gap)]) is var gap && gap > Normal.After+.5 ? gap : 0;
            }

    }

    // What several of them have in common.
    static double Usual(double[] values)
    {
        if (values.Length == 0) return 0;
        var common = values.Select(v => values.Where(o => Math.Abs(o-v) < .6).ToArray()).MaxBy(g => g.Length)!;
        if (common.Length < .25*values.Length) return 0;
        double value = common.Average(), whole = Math.Round(value);
        return Math.Abs(value-whole) < .35 ? whole : Math.Round(value*10)/10;
    }
}
