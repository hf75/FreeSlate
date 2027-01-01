using System.Text;
using Letter = FreeSlate.Pdf.PageReading.Letter;
using Line = FreeSlate.Pdf.PageReading.Line;
using Paragraph = FreeSlate.Pdf.PageReading.Paragraph;

namespace FreeSlate.Pdf;

enum FlowNumber { Page, All }

/// <summary>Something that has a place of its own in the course of a document.</summary>
abstract class FlowBlock(FlowSheet sheet)
{
    internal readonly FlowSheet Sheet = sheet;
    /// <summary>What it fills on its page.</summary>
    internal (double X,double Y,double R,double T) Box;
}

/// <summary>A paragraph as it stands on its page.</summary>
sealed partial class FlowText : FlowBlock
{
    internal readonly Paragraph Source;
    /// <summary>The same one for finding headers and footers.</summary>
    internal readonly ComparedBlock Known;
    internal string Text = "";
    internal List<FlowRun> Runs = [];
    /// <summary>The look of most of its letters.</summary>
    internal FlowLook Look = null!;
    /// <summary>Whether its lines go across the page.</summary>
    internal readonly bool Flat;
    /// <summary>The heights on which the letters of its first and its last line stand.</summary>
    internal readonly double First, Last;
    /// <summary>What its tag says it is.</summary>
    internal readonly string? Role;
    /// <summary>The bullet or the number it begins with, and where the text behind it begins.</summary>
    internal readonly (int End,int Text,double From,double To,double Body)? Label;
    /// <summary>The sign that leads to what stands at the end of the last line.</summary>
    internal readonly char? Leader;
    /// <summary>Where the words behind the wide gaps in its lines begin. The gaps are tabs in its text.</summary>
    internal readonly List<double> Stops = [];
    /// <summary>The lines behind which another one begins although the next word would have found room.</summary>
    readonly HashSet<Line> broken = [];

    /// <summary>How many empty lines of the paragraph follow the one with this number.</summary>
    internal int Empty(int line)
    {
        var lines = Source.Lines;
        if (!Flat || lines.Count < 3 || line+1 >= lines.Count) return 0;
        double usual = lines.Zip(lines.Skip(1),(a,b) => a.Level-b.Level).Min(), times = usual < 1 ? 1 : (lines[line].Level-lines[line+1].Level)/usual;
        return times > 1.7 && Math.Abs(times-Math.Round(times)) < .2 ? Math.Min(99,(int)Math.Round(times)-1) : 0;
    }
    /// <summary>How wide the words are that a space at the beginning of a line holds together with the first one.</summary>
    readonly Dictionary<Line,double> held = [];
    /// <summary>The words of a single letter of which one can see whether the space behind them holds them together with the next word.</summary>
    internal readonly List<(char Letter,bool Held)> Short = [];
    /// <summary>Where each letter stands in its text, on a page with comments or if it is asked for.</summary>
    internal readonly List<(Letter Letter,int Start,int End)> Places = [];
    /// <summary>The signs that lead to notes, and those with which the notes begin.</summary>
    internal readonly List<(int Start,int End,FlowNote Note,bool Own)> Notes = [];
    /// <summary>The formulas in it. Each has a single sign in the text.</summary>
    internal readonly List<(int At,PageReading.Inset Inset)> Insets = [];
    internal bool Backwards => Source.Lines[0].Backwards;
    internal int Rows => Source.Lines.Count;
    /// <summary>How many words are divided at the ends of its lines.</summary>
    internal readonly int Folds;

    /// <summary>The numbers in a header or a footer that tell which page it is, or how many there are.</summary>
    internal IEnumerable<(int Start,int End,FlowNumber Kind)> Numbers
    {
        get
        {
            int from = 0;
            bool counted = false;
            foreach (var word in Known.Words)
            {
                if (word.Key != "#") continue;
                string own = Known.Item.Text[word.Start..word.End];
                int at = Text.IndexOf(own,from,StringComparison.Ordinal);
                if (at < 0) continue;
                from = at+own.Length;
                bool all = own == Sheet.Document.PageCount.ToString() && (counted || own != Sheet.Number.ToString() && own != Sheet.Known.Label);
                counted |= !all;
                yield return (at,from,all ? FlowNumber.All : FlowNumber.Page);
            }
        }
    }

    internal FlowText(FlowSheet sheet,Paragraph source,ComparedBlock known,FlowFonts letters) : base(sheet)
    {
        (Source,Known) = (source,known);
        var lines = source.Lines;
        Flat = lines[0].X > .9998;
        Box = ContentTrace.Nothing;
        foreach (var line in lines) Box = ContentTrace.Union(Box,line.Box);
        (First,Last) = (-lines[0].Level,-lines[^1].Level);
        if (source.Element is { } element && sheet.Reading.Tags is { } tags) Role = tags.Role(element);
        var (text,pieces) = sheet.Reading.Say(source);
        var said = new StringBuilder();
        var leader = PageReading.Leader(lines[^1]);
        int? label = sheet.Reading.Label(lines[0]);
        int ends = 0, begins = 0;
        FlowLook? open = null;
        var (gaps,holds,spacings) = (Gaps(),Holds(),Spacings());
        if (letters.Framed && Flat && !Backwards) Close();
        Letter? before = null;
        for (int p = 0; p < pieces.Count; p++)
        {
            var piece = pieces[p];
            if (piece.Fold)
            {
                // 17.3.3.29. The word can be divided there again.
                Folds++;
                if (open != null) Add("\u00ad",open);
                continue;
            }
            if (piece.Letter is { Blank:false } word)
            {
                int empty = before != null && before.Line != word.Line ? Empty(lines.IndexOf(before.Line)) : 0;
                if (before != null && before.Line != word.Line && (empty != 0 || broken.Contains(before.Line)))
                {
                    while (said.Length != 0 && said[^1] == ' ') Shorten();
                    Add(new string('\n',1+empty),(open ?? Seen(word)) with { Script = 0 });
                }
                else if (gaps.Contains(word))
                {
                    // The spaces in it are not needed any more. A line below them stays.
                    while (said.Length != 0 && said[^1] == ' ') Shorten();
                    Stops.Add(word.From);
                    Add("\t",(open ?? Seen(word)) with { Script = 0 });
                }
                else if (holds.Contains(word) && said.Length != 0 && said[^1] == ' ') said[^1] = '\u00a0';
                before = word;
            }
            if (piece.Letter is not { } letter)
            {
                // A gap between a power or a sign and a word belongs to the word.
                if (piece.End > piece.Start && said is not [.., '\t'])
                {
                    var after = p+1 < pieces.Count && pieces[p+1].Letter is { } following ? Seen(following) : open;
                    // Before it only a formula or a field can stand that is no letter.
                    if (open != null) Add(" ",open with { Script = after!.Script == 0 ? 0 : open.Script, Font = said is [.., >= '\uf020' and <= '\uf0ff'] ? after.Font : open.Font });
                    else if (after != null && said.Length != 0) Add(" ",after with { Below = false, Through = false });
                }
                continue;
            }
            if (leader is var (first,behind) && letter.Line == lines[^1] && letter.Line.Letters.IndexOf(letter) is var at && at >= first && at < behind)
            {
                if (Leader != null) continue;
                Leader = letter.Blank ? '.' : letter.Text[0];
                while (said.Length != 0 && said[^1] == ' ') Shorten();
                Add("\t",open ?? Seen(letter));
                continue;
            }
            if (label is int body && letter.Line == lines[0])
                if (letter.Line.Letters.IndexOf(letter) is var place && place == body) begins = said.Length;
                else if (place < body && !letter.Blank) ends = said.Length+piece.End-piece.Start;
            if (piece.End <= piece.Start)
            {
                // Two spaces between two sentences. Word draws a single one twice where the direction of the text changes.
                if (letter.Blank && letter.Text == " " && open != null && said.Length != 0 && said[^1] == ' ' && before?.Line == letter.Line && (letter.From < letter.Line.To || letter.Line != lines[^1]) && (letters.Spaces || said.Length < 2 || said[^2] != ' ') &&
                    !letter.Line.Letters.Exists(o => o != letter && o.Blank && Math.Abs(o.From-letter.From) < .5*letter.Advance)) Add(" ",open);
                continue;
            }
            if (letter.Inset is { } inset)
            {
                Insets.Add((said.Length,inset));
                Box = ContentTrace.Union(Box,inset.Box);
                if (inset.Field is { } field) Add("\ufffc",Seen(letter) with { Below = field.Lined, Through = false, Spacing = field.Apart });
                else Add("\ufffc",open != null && !letter.Line.Letters.TrueForAll(l => l.Blank || l.Inset != null) ? open with { Script = 0, Below = false, Through = false } : Seen(letter));
                continue;
            }
            string own = Clean(text[piece.Start..piece.End]);
            if (own.Length == 0) continue;
            // Fonts of signs like Wingdings only know numbers, with a character a program takes the sign from another font.
            if (own is [> ' ' and var sign] && letter.Mark.Font is { } font && font.Number(letter.Traced.Glyph) is { } number && letters.Name(font) is not "Symbol" and var family && !letters.Has(family,false,false,sign)) own = number.ToString();
            var (below,through) = sheet.Reading.Lined(letter);
            // A space behind small raised letters belongs to the text if it is as large as that.
            open = letter.Blank && open != null ? open with { Below = below, Through = through, Target = sheet.Target(letter), Script = letter.Size > .85*letter.Line.Size ? 0 : open.Script } : Seen(letter);
            if (sheet.Remarks.Count == 0)
            {
                if (letters.Placed) Places.Add((letter,said.Length,said.Length+own.Length));
                Add(own,open);
            }
            else
            {
                var (x,y) = letter.Line.At((letter.From+letter.To)/2,letter.Line.Level+.3*letter.Line.Size);
                var (dressed,stands) = (open,said.Length);
                foreach (var remark in sheet.Remarks)
                    if (remark.Covers(x,y))
                    {
                        dressed = remark.Dress(dressed);
                        remark.From ??= (this,stands);
                        remark.To = (this,stands+own.Length);
                    }
                Places.Add((letter,stands,stands+own.Length));
                Add(own,dressed);
            }

            FlowLook Seen(Letter one)
            {
                var (under,struck) = sheet.Reading.Lined(one);
                return Looks(one,letters) with { Below = under, Through = struck, Target = sheet.Target(one), Spacing = spacings.GetValueOrDefault(one) };
            }
        }
        Signs();
        Text = said.ToString();
        if (label is int from && ends > 0 && begins > ends)
        {
            var row = lines[0].Letters;
            Label = (ends,begins,row.First(l => !l.Blank).From,row.Take(from).Last(l => !l.Blank).To,row[from].From);
        }
        Look = Runs.Count == 0 ? new("Arial",10,0,false,false) : Runs.GroupBy(r => r.Look with { Below = false, Through = false, Script = 0, Ground = null, Target = null })
            .MaxBy(g => g.Sum(r => Text.AsSpan(r.Start,r.End-r.Start).Trim().Length))!.Key;

        // The font Symbol has numbers instead of characters. A letter or a sign that the font beside it knows is one of that, bullets and all others keep
        // their look.
        void Signs()
        {
            for (int i = 0; i < Runs.Count; i++)
            {
                var (start,end,look) = Runs[i];
                if (look.Font != "Symbol") continue;
                string meant = string.Concat(said.ToString(start,end-start).Select(FlowFonts.Meant));
                var beside = start < ends ? null : Runs.Take(i).Reverse().Concat(Runs.Skip(i+1)).Where(r => r.Look.Font != "Symbol" && r.Start >= ends).Select(r => r.Look).FirstOrDefault();
                bool known = beside != null && meant.All(c => letters.Has(beside.Font,look.Bold,look.Italic,c));
                if (known) Runs[i] = Runs[i] with { Look = look with { Font = beside!.Font } };
                for (int k = start; k < end; k++) said[k] = known ? meant[k-start] : FlowFonts.Numbered(said[k]);
            }
        }

        // Gaps that are much wider than the others in their line. Behind a number or a bullet there always is one, and before dots as well.
        HashSet<Letter> Gaps()
        {
            var result = new HashSet<Letter>(ReferenceEqualityComparer.Instance);
            if (!Flat || Backwards) return result;
            var all = new List<(Line Line,double From,Letter Next)>();
            foreach (var line in lines)
            {
                var words = line.Letters.Where(l => !l.Blank).ToArray();
                double size = line.Size;
                var between = words.Zip(words.Skip(1)).Select(p => p.Second.From-p.First.To).ToArray();
                var usual = between.Where(g => g > .12*size).Order().ToArray();
                // Words that have been moved apart until they fill the line.
                if (source.Alignment == PdfTextAlignment.Justify && usual.Length > 1 && line.To > source.Right-1 && usual[^1]-usual[0] < .04*size+.3) continue;
                double least = Math.Max(1.3*size,usual.Length > 2 ? 2.6*usual[usual.Length/2] : 0);
                var body = label is int at && line == lines[0] ? line.Letters[at] : null;
                int leads = leader is var (first,_) && line == lines[^1] ? first : int.MaxValue;
                for (int i = 0; i < between.Length; i++)
                    if (between[i] > least && words[i+1] != body && line.Letters.IndexOf(words[i+1]) < leads && !(letters.Whole && Filled(line,words[i],words[i+1]))) all.Add((line,words[i].To,words[i+1]));
            }
            // Each of them must find its own place before any other.
            var places = all.ConvertAll(g => g.Next.From);
            if (all.Count == 0 || all.Exists(g => places.Exists(p => p > g.From+.5 && p < g.Next.From-.5)) || lines.Count > 1 && source.Alignment is PdfTextAlignment.Center or PdfTextAlignment.Right) return result;
            foreach (var gap in all) result.Add(gap.Next);
            return result;

            static bool Filled(Line line,Letter from,Letter to) => from.Mark.Object == to.Mark.Object &&
                line.Letters.Where(l => l.Blank && l.From > from.From && l.From < to.From && l.Mark.Object == from.Mark.Object).Sum(l => l.Advance) > .8*(to.From-from.To);
        }

        // A line that ends although its cell has room for the next word ends by a sign of its own.
        void Close()
        {
            for (int i = 0; i+1 < lines.Count; i++)
                if (Ends(lines[i],lines[i+1])) broken.Add(lines[i]);
        }

        // The first letters of the words that a space holds together with the one before them. A word goes to the next line without need if it does.
        HashSet<Letter> Holds()
        {
            var result = new HashSet<Letter>(ReferenceEqualityComparer.Instance);
            if (!Flat || Backwards || lines.Count < 2 || source.Alignment is PdfTextAlignment.Center or PdfTextAlignment.Right) return result;
            double limit = source.Alignment == PdfTextAlignment.Justify ? source.Right : lines.Max(l => l.To);
            for (int i = 0; i+1 < lines.Count; i++)
            {
                if (lines[i].Letters.FindAll(l => !l.Blank) is [.., var gap, var end] && end.Text.Length == 1 && char.IsLetter(end.Text[0]) && (lines[i].Letters.IndexOf(end)-lines[i].Letters.IndexOf(gap) > 1 || sheet.Reading.Parts(gap,end))) Short.Add((char.ToLowerInvariant(end.Text[0]),false));
                if (source.Alignment == PdfTextAlignment.Justify) Narrow(lines[i]);
                var (line,next) = (lines[i],Words(lines[i+1]).Take(4).ToArray());
                if (next.Length < 2 || Words(line).ToArray() is not { Length:>1 } own || own[^1][^1].Text is "-" or "\u2010") continue;
                double space = Space(line), free = limit-line.To+own.Zip(own.Skip(1),(a,b) => b[0].From-a[^1].To-space*Math.Max(1,Blanks(line,a[^1],b[0]))).Sum(), wide = space+next[0][^1].To-next[0][0].From;
                if (wide > free-.6) continue;
                int count = 1;
                while (count < next.Length && count < 4 && wide <= free+.2 && Hold(Said(next[count-1]),Said(next[count]))) wide += space+next[count][^1].To-next[count++][0].From;
                if (wide <= free+.2 || count == 1)
                {
                    // 17.3.3.1. Even a line that ends by a sign of its own is as wide as the others here.
                    if (source.Alignment == PdfTextAlignment.Justify && free-wide > .02*(limit-source.Left)) broken.Add(line);
                    continue;
                }
                for (int k = 1; k < count; k++) result.Add(next[k][0]);
                held[lines[i+1]] = wide-space-(next[0][^1].To-next[0][0].From);
            }
            return result;

            // 17.18.44. In a line that is spread out to its edge such a space stays as wide as the font makes it.
            void Narrow(Line line)
            {
                var words = Words(line).ToArray();
                var gaps = words.Zip(words.Skip(1),(a,b) => (b[0],Wide:Blanks(line,a[^1],b[0]) < 2 ? b[0].From-a[^1].To : double.NaN)).ToArray();
                var wide = gaps.Where(g => !double.IsNaN(g.Wide)).Select(g => g.Wide).Order().ToArray();
                if (wide.Length < 4) return;
                double space = Space(line), usual = wide[wide.Length*3/4], more = usual-space;
                if (more < Math.Max(.6,.2*space) || wide.Count(w => w > usual-.25*more) < 3 || wide.Any(w => w > space+.4*more && w < space+.75*more)) return;
                for (int i = 0; i < gaps.Length; i++)
                {
                    bool own = Math.Abs(gaps[i].Wide-space) < .4*more;
                    if (own) result.Add(gaps[i].Item1);
                    if ((own || gaps[i].Wide > usual-.25*more) && words[i] is [{ Text: [var single] }] && char.IsLetter(single)) Short.Add((char.ToLowerInvariant(single),own));
                }
            }

            static string Said(Letter[] word) => string.Concat(word.Select(l => l.Text));

            static int Blanks(Line line,Letter from,Letter to) => line.Letters.IndexOf(to)-line.Letters.IndexOf(from)-1;

            // A preposition of one letter or two, a number and what it counts, an abbreviation, or a sign on its own.
            static bool Hold(string first,string second) => first.Length != 0 && second.Length != 0 && (first.Length is 1 or 2 && char.IsLetter(first[0]) || char.IsDigit(first[^1]) || first[^1] == '.' && first.Length < 6 || first is "\u00a7" or "\u00ab" or "\u2013" || !second.Any(char.IsLetterOrDigit) || char.IsDigit(second[0]) && first.Length < 5);

            double Space(Line line) => line.Letters.Find(l => l.Blank && l.Text is " " or "\u00a0" && l.Traced.Width > 0) is { } blank ? blank.Traced.Width*blank.Em : sheet.Reading.Gap(source,line.Letters.First(l => !l.Blank));
        }

        // 17.3.2.35. How much further apart letters are than their font wants it. Single words can have a distance of their own.
        Dictionary<Letter,double> Spacings()
        {
            var result = new Dictionary<Letter,double>(ReferenceEqualityComparer.Instance);
            if (!Flat || Backwards) return result;
            var words = lines.SelectMany(Words).Select(w => (Letters:w,More:w.Zip(w.Skip(1)).Where(p => p.First.Style == p.Second.Style && p.First.Em > 0).Select(p => p.Second.Along-p.First.Along-p.First.Traced.Width*p.First.Em).Order().ToArray())).ToArray();
            foreach (var group in words.GroupBy(w => w.Letters[0].Style))
            {
                var all = group.SelectMany(w => w.More).Order().ToArray();
                double size = group.Key.Size, usual = all.Length < 3 ? 0 : all[all.Length/2];
                foreach (var (own,more) in group)
                {
                    double value = more.Length > 1 && more[more.Length/2] is var middle && Math.Abs(middle-usual) is var other && other > Math.Max(.35,.03*size) && more[^1]-more[0] < .5*other+.1 ? middle : usual;
                    if (Math.Abs(value) < Math.Max(.1,.01*size)) continue;
                    foreach (var letter in own) result[letter] = Math.Round(value*20)/20;
                }
            }
            return result;
        }

        void Add(string own,FlowLook look)
        {
            if (Runs.Count != 0 && Runs[^1].Look == look) Runs[^1] = Runs[^1] with { End = said.Length+own.Length };
            else Runs.Add(new(said.Length,said.Length+own.Length,look));
            said.Append(own);
        }

        void Shorten()
        {
            said.Length--;
            Runs[^1] = Runs[^1] with { End = said.Length };
            if (Runs[^1].End <= Runs[^1].Start) Runs.RemoveAt(Runs.Count-1);
        }
    }

    /// <summary>Whether the first word of the next line would have had room at the end of one, in a cell whose edges cut off both of them. Measured: Excel leaves up to 5 points free there.</summary>
    internal bool Ends(Line line,Line next) => line.Letters.Find(l => !l.Blank)?.Mark.Look is { } look && Words(next).FirstOrDefault() is { Length:>0 } word &&
        look.Clip.R-look.Clip.X-(line.To-line.From)-(word[^1].To-word[0].From) > 2.5+.65*line.Size;

    IEnumerable<Letter[]> Words(Line line)
    {
        var word = new List<Letter>();
        foreach (var letter in line.Letters)
        {
            if (word.Count != 0 && (letter.Blank || Sheet.Reading.Parts(word[^1],letter)))
            {
                yield return [.. word];
                word.Clear();
            }
            if (!letter.Blank) word.Add(letter);
        }
        if (word.Count != 0) yield return [.. word];
    }

    /// <summary>Holds words of these letters together with the ones behind them.</summary>
    internal void Hold(Func<char,bool> letters)
    {
        if (!Text.Contains(' ')) return;
        var text = Text.ToCharArray();
        for (int i = 1; i+1 < text.Length; i++)
            if (text[i] == ' ' && char.IsLetter(text[i-1]) && (i == 1 || !char.IsLetterOrDigit(text[i-2]) && text[i-2] is not ('.' or '-' or '\'' or '\u2019')) && char.IsLetterOrDigit(text[i+1]) && letters(char.ToLowerInvariant(text[i-1]))) text[i] = '\u00a0';
        Text = new(text);
    }

    /// <summary>Puts a tab in place of the spaces between the number it begins with and the text behind that.</summary>
    internal void Part()
    {
        if (Label is not var (end,from,_,_,_) || from <= end) return;
        int less = from-end-1;
        int Moved(int at) => at <= end ? at : Math.Max(end+1,at-less);
        Text = Text[..end]+"\t"+Text[from..];
        for (int i = Runs.Count-1; i >= 0; i--)
        {
            Runs[i] = Runs[i] with { Start = Moved(Runs[i].Start), End = Moved(Runs[i].End) };
            if (Runs[i].End <= Runs[i].Start) Runs.RemoveAt(i);
        }
        for (int i = 0; i < Notes.Count; i++) Notes[i] = Notes[i] with { Start = Moved(Notes[i].Start), End = Moved(Notes[i].End) };
        for (int i = 0; i < Places.Count; i++) Places[i] = Places[i] with { Start = Moved(Places[i].Start), End = Moved(Places[i].End) };
        for (int i = 0; i < Insets.Count; i++) Insets[i] = Insets[i] with { At = Moved(Insets[i].At) };
    }

    // XML 1.0, 2.2. Some signs must not stand in a document.
    internal static string Clean(string text)
    {
        // Signs for several letters that are drawn as one, and parts of Chinese letters that some programs name instead of letters with the same look.
        if (text.AsSpan().ContainsAnyInRange('\ufb00','\ufb06') || text.AsSpan().ContainsAnyInRange('\u2e80','\u2fd5'))
            text = string.Concat(text.Select(c => c is >= '\ufb00' and <= '\ufb06' or >= '\u2f00' and <= '\u2fd5' ? c.ToString().Normalize(NormalizationForm.FormKC) : c is >= '\u2e80' and < '\u2f00' ? Letter(c).ToString() : c.ToString()));
        foreach (char c in text)
            if (c is < ' ' or '\ufffc' or '\ufffe' or '\uffff' or '\u00ad' || char.IsSurrogate(c)) return new([.. Kept(text)]);
        return text;

        static char Letter(char radical) => radical switch
        {
            '\u2e9f' => '\u6bcd', '\u2ea0' => '\u6c11', '\u2ec1' => '\u864e', '\u2ec4' => '\u897f', '\u2ec5' => '\u89c1', '\u2ec6' => '\u89d2', '\u2ec9' => '\u8d1d', '\u2ecb' => '\u8f66',
            '\u2ed1' => '\u9577', '\u2ed3' => '\u957f', '\u2ed4' => '\u95e8', '\u2ed8' => '\u9752', '\u2edb' => '\u98ce', '\u2edc' => '\u98de', '\u2edd' => '\u98df', '\u2ee2' => '\u9a6c',
            '\u2ee5' => '\u9c7c', '\u2ee6' => '\u9e1f', '\u2ee9' => '\u9ec4', '\u2eeb' => '\u6589', '\u2eed' => '\u6b6f', '\u2eef' => '\u7adc', '\u2ef2' => '\u4e80', '\u2ef3' => '\u9f9f', _ => radical
        };

        static IEnumerable<char> Kept(string text)
        {
            for (int i = 0; i < text.Length; i++)
                if (char.IsHighSurrogate(text[i]) && i+1 < text.Length && char.IsLowSurrogate(text[i+1]))
                {
                    yield return text[i++];
                    yield return text[i];
                }
                else if (text[i] is '\t' or '\n') yield return ' ';
                else if (!char.IsSurrogate(text[i]) && text[i] is >= ' ' and not ('\ufffc' or '\ufffe' or '\uffff' or '\u00ad')) yield return text[i];
        }
    }

    FlowLook Looks(Letter letter,FlowFonts letters)
    {
        var (line,style) = (letter.Line,letter.Style);
        double size = letter.Size, share = size/line.Size, up = (line.Across(letter.X,letter.Y)-line.Level)/line.Size;
        int script = share is < .4 or > .85 ? 0 : up > .12 ? 1 : up < -.04 ? -1 : 0;
        if (script != 0) size = share is > .5 and < .8 ? line.Size : size*1.5;
        var ground = Sheet.Marker(line,letter);
        if (ground != null) ground.Used = true;
        // A program can also draw letters stronger or slanted that a font does not have.
        var (bold,italic) = (style.Bold,style.Italic);
        if (style.Font is { } font)
        {
            var own = letters.Style(font);
            (bold,italic) = (own.Bold || bold && !font.Bold,own.Italic || italic && !font.Slanted);
        }
        // 17.3.2.43. Letters that are wider or narrower than those of the font.
        double wide = style.Font?.Vertical == true || letter.Size <= 0 ? 1 : letter.Em/letter.Size;
        return new(letters.Name(style.Font),Math.Max(.5,Math.Round(size/letters.Step,MidpointRounding.AwayFromZero)*letters.Step),FlowSheet.Plain(Sheet.Tint(letter)),bold,italic) { Script = script, Ground = ground?.Color, Wide = Math.Abs(wide-1) < .025 || wide is < .1 or > 6 ? 100 : (int)Math.Round(100*wide) };
    }

    /// <summary>How far the lines reach that stand in full, and how far they could at most go, as their words tell. For text that is
    /// read from the right to the left both are negative.</summary>
    /// <param name="moved">How much farther a line would go if nothing stood beside it.</param>
    internal (double Least,double Most) Reach(Func<Line,double>? moved = null)
    {
        double least = double.MinValue, most = double.MaxValue;
        for (int i = 0; i < Source.Lines.Count; i++)
        {
            var line = Source.Lines[i];
            double end = (Backwards ? -line.From : line.To)+(moved?.Invoke(line) ?? 0);
            least = Math.Max(least,end);
            if (i+1 < Source.Lines.Count) most = Math.Min(most,end+Sheet.Reading.Follower(line,Source.Lines[i+1])+held.GetValueOrDefault(Source.Lines[i+1]));
        }
        return (least,most);
    }
}
