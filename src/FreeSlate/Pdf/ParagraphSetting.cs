using System.Globalization;
using System.Text;
using FreeSlate.Text;
using Letter = FreeSlate.Pdf.PageReading.Letter;
using Line = FreeSlate.Pdf.PageReading.Line;

namespace FreeSlate.Pdf;

/// <summary>A change in what a paragraph says.</summary>
/// <param name="Start">Where it begins in the text of the paragraph.</param>
/// <param name="Text">What comes in the place of the text that was there. Without it the text stays, and only its look changes.</param>
/// <param name="Look">What is different in its look, compared with the letters that were there.</param>
sealed record TextEdit(int Start,int Length,string? Text,PdfTextLook? Look = null)
{
    /// <summary>Scripts whose letters depend on their neighbors.</summary>
    internal static bool Shaped(char c) => Backwards(c) || c is >= '\u0900' and <= '\u109f' or >= '\u1780' and <= '\u17ff' or >= '\u1a00' and <= '\u1aff';

    internal static bool Backwards(char c) => c is >= '\u0590' and <= '\u08ff' or >= '\ufb1d' and <= '\ufdff' or >= '\ufe70' and <= '\ufeff';

    /// <summary>The part of a change of text that changes something, so that all other letters keep their look and their distances.</summary>
    /// <param name="said">What the paragraph says.</param>
    /// <returns>None if it says the same as before.</returns>
    internal TextEdit? Least(string said)
    {
        if (Text == null) return this;
        var before = said.AsSpan(Start,Length);
        int first = before.CommonPrefixLength(Text), last = 0, most = Math.Min(before.Length,Text.Length);
        if (first == before.Length && first == Text.Length) return null;
        // What belongs together is not divided.
        while (first > 0 && (Joined(before,first) || Joined(Text,first))) first--;
        while (last < most-first && before[^(last+1)] == Text[^(last+1)]) last++;
        while (last > 0 && (Joined(before,before.Length-last) || Joined(Text,Text.Length-last))) last--;
        // New letters at the beginning look like those that they come before.
        if (first == 0 && last == before.Length && last > 0)
            do last--;
            while (last > 0 && Joined(before,before.Length-last));
        return new(Start+first,Length-first-last,Text[first..^last],Look);

        static bool Joined(ReadOnlySpan<char> text,int at) => at > 0 && at < text.Length && (char.IsLowSurrogate(text[at]) || text[at] is '\u200c' or '\u200d' || text[at-1] is '\u200c' or '\u200d' ||
            CharUnicodeInfo.GetUnicodeCategory(text[at]) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark ||
            Shaped(text[at]) && Shaped(text[at-1]));
    }
}

/// <summary>Sets the lines of a paragraph anew after its text has changed. The letters that stay keep their look and their
/// distance from each other, and lines in which nothing has changed keep their words.</summary>
sealed class ParagraphSetting
{
    internal enum Kind { Letter, Word, Gap, Seam }

    /// <summary>The smallest part of a paragraph: a letter that stays, a word that is new, a space, or only the end of a line.</summary>
    /// <param name="model">The letter itself, or the one whose look the new text takes.</param>
    /// <param name="number">Which part of the paragraph it has been, or -1.</param>
    internal sealed class Atom(Kind kind,Letter model,string text,int number)
    {
        internal readonly Kind Kind = kind;
        internal readonly Letter Model = model;
        internal readonly string Text = text;
        internal readonly int Number = number;
        /// <summary>Whether it is a letter of the page.</summary>
        internal bool Own;
        /// <summary>The number of the line that has begun behind it, if a line of the paragraph has ended here.</summary>
        internal int Next;
        /// <summary>Whether a new line has to begin.</summary>
        internal bool Break;
        /// <summary>Whether it is a space that follows another one, or the end of a line.</summary>
        internal bool Silent;
        /// <summary>Whether it is a hyphen that only stands where a word is divided.</summary>
        internal bool Fold;
        /// <summary>Whether something else has stood before it.</summary>
        internal bool Fresh;
        internal PdfTextLook? Look;
        internal double Scale = 1;
        /// <summary>How far the pen moves, and how far the letters themselves reach.</summary>
        internal double Width, Reach;
        /// <summary>New text with the font of the model, or with one of its own.</summary>
        internal CodedLetter[]? Codes;
        internal PdfTextFormat? Format;
        /// <summary>The string that new text comes into, and before which of its letters.</summary>
        internal (ContentTrace.TextMark Mark,int Index) Into;
        /// <summary>UAX #9. Even for what is read from left to right, odd for what is read from right to left.</summary>
        internal byte Level;

        // The result.
        internal bool Shown;
        internal int Row;
        internal double At;
    }

    /// <summary>What lies between two parts of a line, and where the line can end.</summary>
    sealed class Joint
    {
        internal readonly List<Atom> Blanks = [];
        internal Atom? Fold;
        internal bool Forced, Touched;
        /// <summary>Whether it lies within an address, which is only divided if it has no room in a line of its own.</summary>
        internal bool Weak;
        /// <summary>The place in a line of the paragraph where something has begun, like the text behind a number.</summary>
        internal (int Line,double At)? Stop;
        /// <summary>The line of the paragraph that has begun behind it.</summary>
        internal int Next;
        /// <summary>The distance that was there.</summary>
        internal double? Own;
    }

    /// <summary>Letters that always stay together.</summary>
    sealed class Segment(Joint before)
    {
        internal readonly Joint Before = before;
        internal readonly List<Atom> Atoms = [];
        internal readonly List<double> Places = [];
        internal double Width, Pen;
        internal bool Touched;
        /// <summary>The line of the paragraph that has begun with it.</summary>
        internal int Old = -1;
    }

    /// <param name="Old">The line of the paragraph whose words it has, or -1.</param>
    internal sealed record Row(int First,int Behind,int Old)
    {
        internal double From, To, Level;
    }

    readonly PageReading reading;
    readonly PageReading.Paragraph paragraph;
    readonly Typesetter setter;
    readonly List<PageReading.Piece> pieces;
    readonly List<Atom> atoms = [];
    readonly List<Segment> segments = [];
    readonly Joint tail;
    readonly bool spread;
    // Whether something is read from right to left, and whether the whole paragraph is.
    bool mixed, backwards;
    // The dots that lead to the end of the last line, and what stands there.
    readonly List<Atom> dots = [], ending = [];
    double endingWidth;

    /// <summary>What the paragraph said before.</summary>
    internal string Said { get; }
    internal PageReading.Paragraph Paragraph => paragraph;
    /// <summary>All parts in the order in which they are read, also those that have no place in the end.</summary>
    internal IEnumerable<Atom> Atoms => atoms.Concat(dots).Concat(ending);
    internal List<Row> Rows { get; } = [];
    /// <summary>The size of everything, compared with how it was.</summary>
    internal double Scale { get; private set; } = 1;
    /// <summary>How much further down the paragraph reaches.</summary>
    internal double Growth { get; private set; }
    /// <summary>Whether something does not find room in its line.</summary>
    internal bool Overfull { get; private set; }

    internal ParagraphSetting(PageReading reading,PageReading.Paragraph paragraph,Typesetter setter,IReadOnlyList<TextEdit> edits)
    {
        (this.reading,this.paragraph,this.setter) = (reading,paragraph,setter);
        (Said,pieces) = reading.Say(paragraph);
        spread = paragraph.Alignment == PdfTextAlignment.Justify;
        Gather(Whole(edits));
        Unify();
        Direct();
        Note();
        Lead();
        tail = Divide();
        Measure();
        FindStops();
    }

    /// <summary>Whether something begins at a place of its own in a line, because the distance before it is much wider than a space, or
    /// because the next line begins below it.</summary>
    double? Stop(Letter letter)
    {
        var line = letter.Line;
        int at = line.Letters.IndexOf(letter), last = at-1;
        if (letter.Blank || line.Backwards) return null;
        while (last >= 0 && line.Letters[last].Blank) last--;
        if (last < 0 || !reading.Apart(line.Letters[last],letter) && last == at-1) return null;
        double gap = letter.From-line.Letters[last].To, usual = reading.Gap(paragraph,letter);
        return gap > (spread ? 3 : 1.8)*usual+.1*letter.Size || line == paragraph.Lines[0] && reading.Label(line) == at ? gap : null;
    }

    void FindStops()
    {
        if (mixed) return;
        for (int i = 1; i < segments.Count; i++)
        {
            var (joint,before,first) = (segments[i].Before,segments[i-1].Atoms[^1].Model,segments[i].Atoms[0].Model);
            if (joint.Blanks.Count == 0 || before == first || before.Line != first.Line || Stop(first) is not double gap) continue;
            if (paragraph.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify) joint.Stop = (paragraph.Lines.IndexOf(first.Line),first.From);
            else joint.Own ??= gap;
        }
    }

    // 14.8.5.4. The entry of a table of contents. Its number stays at the edge, whatever comes before the dots.
    void Lead()
    {
        var last = paragraph.Lines[^1];
        if (mixed || PageReading.Leader(last) is not var (first,behind)) return;
        var leading = last.Letters.GetRange(first,behind-first).ToHashSet();
        int from = atoms.FindIndex(a => a.Own && leading.Contains(a.Model)), to = atoms.FindLastIndex(a => a.Own && leading.Contains(a.Model));
        if (from < 0 || atoms.Skip(from).Take(to-from+1).Any(a => a.Kind == Kind.Word)) return;
        dots.AddRange(atoms.Skip(from).Take(to-from+1).Where(a => a.Own && a.Kind == Kind.Letter));
        ending.AddRange(atoms.Skip(to+1));
        atoms.RemoveRange(from,atoms.Count-from);
        int behindLast = ending.FindLastIndex(a => a.Kind is Kind.Letter or Kind.Word);
        for (int i = 0; i <= behindLast; i++) endingWidth += i < behindLast ? Between(ending[i],ending[i+1]) : ending[i].Reach;
    }

    // What the edits do.

    // A letter can stand for several characters. If only some of them change, the others are written anew with them.
    List<TextEdit> Whole(IReadOnlyList<TextEdit> edits)
    {
        var result = new List<TextEdit>();
        // Without what follows the change itself in its last letter, and where that begins.
        string body = "";
        int behind = 0;
        foreach (var edit in edits.OrderBy(e => e.Start))
        {
            int start = edit.Start, end = edit.Start+edit.Length;
            if (start < 0 || edit.Length < 0 || end > Said.Length) throw new ArgumentException("The range lies beyond the text of the paragraph.",nameof(edits));
            if (result.Count != 0 && start < behind) throw new ArgumentException("Two changes concern the same text.",nameof(edits));
            if (edit.Text == null)
            {
                foreach (var part in Restyled(edit)) result.Add(part);
                (body,behind) = ("",end);
                continue;
            }
            int from = start, to = end;
            foreach (var piece in pieces)
            {
                if (piece.Letter == null || piece.End-piece.Start < 2) continue;
                if (piece.Start < start && start < piece.End) from = Math.Min(from,piece.Start);
                if (piece.Start < end && end < piece.End) to = Math.Max(to,piece.End);
            }
            if (result.Count != 0 && from < result[^1].Start+result[^1].Length)
            {
                var last = result[^1];
                body += Said[behind..start]+edit.Text;
                to = Math.Max(to,last.Start+last.Length);
                result[^1] = new(last.Start,to-last.Start,body+Said[end..to],edit.Look ?? last.Look);
            }
            else
            {
                body = Said[from..start]+edit.Text;
                result.Add(new(from,to-from,body+Said[end..to],edit.Look));
            }
            behind = end;
        }
        return result;
    }

    // Letters that keep their font only change their color or their size. The others are set anew, each with the look it had apart from that.
    IEnumerable<TextEdit> Restyled(TextEdit edit)
    {
        int from = -1, to = -1;
        Letter? model = null;
        foreach (var piece in pieces)
        {
            if (piece.Letter is not { } letter || piece.End <= piece.Start || !Concerns(edit,piece)) continue;
            if (model != null && letter.Style != model.Style && !letter.Blank)
            {
                yield return Part();
                (from,model) = (-1,null);
            }
            if (from < 0) from = piece.Start;
            model ??= letter;
            to = piece.End;
        }
        if (model != null) yield return Part();

        TextEdit Part() => new(from,to-from,Same(edit.Look,model!) ? null : Said[from..to],edit.Look);
    }

    static bool Concerns(TextEdit edit,PageReading.Piece piece) => piece.End > piece.Start ? piece.Start < edit.Start+edit.Length && piece.End > edit.Start :
        edit.Start < piece.Start && piece.Start < edit.Start+edit.Length;

    void Gather(List<TextEdit> edits)
    {
        int next = 0, skipped = -1, line = 0;
        TextEdit? now = null;
        for (int i = 0; i <= pieces.Count; i++)
        {
            while (next < edits.Count && (i == pieces.Count || pieces[i].Start >= edits[next].Start && !(pieces[i].Start == pieces[i].End && pieces[i].Start == edits[next].Start)))
            {
                now = edits[next++];
                Insert(now,i);
                // Between two words of which nothing is left one space is enough.
                if (now.Text is not "" || Said.AsSpan(now.Start,now.Length).IsWhiteSpace() || atoms.Count != 0 && atoms[^1].Kind != Kind.Gap) continue;
                for (int k = i; k < pieces.Count; k++)
                {
                    if (Concerns(now,pieces[k])) continue;
                    if (Blank(pieces[k])) skipped = k;
                    else if (pieces[k].Letter == null && pieces[k].Start == pieces[k].End) continue;
                    break;
                }
            }
            if (i == pieces.Count) break;
            var piece = pieces[i];
            if (piece.Ends) line++;
            var model = piece.Letter ?? atoms.FindLast(a => a.Own)?.Model ?? pieces.Skip(i).First(p => p.Letter != null).Letter!;
            string text = Said[piece.Start..piece.End];
            var concerning = now != null && Concerns(now,piece) ? now : null;
            if (concerning?.Text != null || i == skipped)
            {
                if (piece.Ends) atoms.Add(new(Kind.Seam,model,"",i) { Next = line });
                continue;
            }
            if (piece.Letter is { } letter)
            {
                double scale = concerning?.Look?.Size is double size && letter.Size > 0 ? size/letter.Size : 1;
                atoms.Add(new(letter.Blank ? Kind.Gap : Kind.Letter,letter,letter.Blank ? " " : text,i)
                {
                    Own = true, Fold = piece.Fold, Silent = letter.Blank && piece.End == piece.Start, Look = concerning?.Look, Scale = scale, Width = letter.Step*scale, Reach = letter.Advance*scale
                });
            }
            else if (piece.End > piece.Start) atoms.Add(new(Kind.Gap,model," ",i) { Next = piece.Ends ? line : 0, Width = reading.Space(model.Line) });
            else atoms.Add(new(Kind.Seam,model,"",i) { Next = line });
        }
    }

    static bool Blank(PageReading.Piece piece) => piece.Letter?.Blank ?? piece.End > piece.Start;

    static bool Symbolic(Letter letter) => letter.Text.Length == 0 || letter.Text[0] is >= '\ue000' and <= '\uf8ff' or '•' or '▪' or '●' or '◦' ||
        letter.Style.Font?.Name is { } name && (name.Contains("Symbol",StringComparison.OrdinalIgnoreCase) || name.Contains("Dingbats",StringComparison.OrdinalIgnoreCase));

    void Insert(TextEdit edit,int at)
    {
        if (string.IsNullOrEmpty(edit.Text)) return;
        Letter? first = null, model = null;
        for (int i = at; i < pieces.Count && (Concerns(edit,pieces[i]) || pieces[i].Letter == null) && model == null; i++)
            if (pieces[i].Letter is { } letter && Concerns(edit,pieces[i]))
            {
                first ??= letter;
                if (!letter.Blank) model = letter;
            }
        model ??= first;
        if (model != null)
        {
            Type(edit.Text,model,(model.Mark,model.Index),edit.Look);
            return;
        }
        // What only comes in looks like the text before it.
        Letter? before = null, after = null;
        for (int i = at-1; i >= 0 && before == null; i--) before = pieces[i].Letter;
        for (int i = at; i < pieces.Count && after == null; i++) after = pieces[i].Letter;
        // The number of a heading or an entry of a list can look different.
        bool begins = before != null && after != null && before.Line == after.Line && (at == 0 || Blank(pieces[at-1])) && (Stop(after) != null || reading.Label(after.Line) == after.Line.Letters.IndexOf(after));
        if (before != null && (after == null || !Symbolic(before) && !begins)) Type(edit.Text,before,(before.Mark,before.Index+1),edit.Look);
        else Type(edit.Text,after!,(after!.Mark,after.Index),edit.Look);
    }

    // New letters.

    static bool Space(char c) => char.IsWhiteSpace(c) && c is not ('\u00a0' or '\u202f' or '\u2007');

    /// <summary>9.4.4. The number of an array that moves the pen as far as a letter would.</summary>
    double Way(Letter model,PdfFont.Letter letter) =>
        -1000*((model.Mark.Font!.Vertical ? letter.AdvanceY : letter.Width)+(model.Mark.CharSpace+(letter.Space ? model.Mark.WordSpace : 0))/model.Mark.Size);

    static bool Same(PdfTextLook? look,Letter model) => look == null || (look.Font == null || look.Font.Equals(model.Style.Font!.Family,StringComparison.OrdinalIgnoreCase)) &&
        (look.Bold ?? model.Style.Bold) == model.Style.Bold && (look.Italic ?? model.Style.Italic) == model.Style.Italic;

    /// <summary>What letters look like that are set anew.</summary>
    PdfTextFormat Format(Letter model,PdfTextLook? look)
    {
        var style = model.Style;
        double wide = Math.Abs(model.Em)/Math.Abs(model.Mark.Size)/Math.Max(1e-9,model.Mark.Scale);
        return new()
        {
            Font = look?.Font ?? style.Font!.Substitute, Size = Math.Max(.1,look?.Size ?? style.Size), Bold = look?.Bold ?? style.Bold, Italic = look?.Italic ?? style.Italic,
            Color = look?.Color ?? style.Color & 0xffffff, LetterSpacing = double.IsFinite(wide) ? Math.Clamp(Math.Round(reading.Spacing(model)*wide,3),-100,100) : 0
        };
    }

    /// <summary>How much wider letters are than they would have to be for their height.</summary>
    internal static double Stretch(Letter letter)
    {
        var place = letter.Traced.Place;
        double wide = double.Hypot(place.A,place.B), high = Math.Abs(place.A*place.D-place.B*place.C)/Math.Max(1e-12,wide);
        return high > 1e-9 ? Math.Clamp(wide/high,.1,10) : 1;
    }

    void Type(string text,Letter model,(ContentTrace.TextMark,int) into,PdfTextLook? look,bool set = false)
    {
        text = text.ReplaceLineEndings("\n");
        var font = model.Style.Font ?? throw new NotSupportedException("Text whose font is missing cannot be changed.");
        // Each word that the font of the page has all letters for is set with it.
        bool same = !set && Same(look,model) && !text.Any(TextEdit.Shaped);
        double scale = look?.Size is double size && model.Size > 0 ? size/model.Size : 1;
        PdfTextFormat? format = null;
        for (int from = 0,to; from < text.Length; from = to)
        {
            to = from+1;
            if (Space(text[from]))
            {
                if (text[from] == '\n') atoms.Add(new(Kind.Gap,model,"",-1) { Break = true });
                else if (!same) atoms.Add(new(Kind.Gap,model," ",-1) { Look = look, Format = format ??= Other(), Into = into, Width = Typed(" ",format,model) });
                else if (Code(font,new(' ')) is { } space) atoms.Add(Coded(" ",[space],Kind.Gap));
                else atoms.Add(new(Kind.Gap,model," ",-1) { Look = look, Width = reading.Space(model.Line)*scale });
                continue;
            }
            while (to < text.Length && !Space(text[to])) to++;
            string word = text[from..to];
            bool own = same && word.EnumerateRunes().All(r => Code(font,r) != null);
            var ends = LineBreaker.Opportunities(word);
            for (int first = 0,behind; first < word.Length; first = behind)
            {
                for (behind = first+1; behind < word.Length && !ends[behind-1]; behind++) { }
                string part = word[first..behind];
                if (own) atoms.Add(Coded(part,part.EnumerateRunes().Select(r => Code(font,r)!.Value),Kind.Word));
                else
                {
                    double wide = Typed(part,format ??= Other(),model);
                    atoms.Add(new(Kind.Word,model,part,-1) { Look = look, Format = format, Into = into, Width = wide, Reach = wide });
                }
            }
        }

        PdfTextFormat Other() => font.Vertical || model.Mark.Mode >= 4 ? throw new NotSupportedException("Vertical text, and text that is a clip path, can only get letters that its font has.") : Format(model,look);

        Atom Coded(string said,IEnumerable<(byte[] Code,PdfFont.Letter Letter)> letters,Kind kind)
        {
            var codes = new List<CodedLetter>();
            double way = 0, last = 0, odd = Math.Round(1000*(model.Mark.CharSpace-reading.Spacing(model))/model.Mark.Size,1);
            string? before = null;
            foreach (var (code,letter) in letters)
            {
                if (before != null)
                {
                    double after = Math.Round(-1000*reading.Kerning(model,before,letter.Text),1);
                    codes[^1] = codes[^1] with { After = codes[^1].After+after };
                    way += after;
                }
                double back = Way(model,letter);
                codes.Add(new(code,back,odd));
                way += back+odd;
                last = back+odd+1000*(font.Vertical ? letter.AdvanceY : letter.Width);
                before = letter.Text;
            }
            return new(kind,model,said,-1) { Look = look, Scale = scale, Into = into, Codes = [.. codes], Width = -way/1000*model.Em*scale, Reach = -(way-last)/1000*model.Em*scale };
        }
    }

    static (byte[] Code,PdfFont.Letter Letter)? Code(PdfFont font,Rune character) => font.Code(character) ?? (character.Value is 0xa0 or 0x202f or 0x2007 ? font.Code(new(' ')) : null);

    double Typed(string text,PdfTextFormat format,Letter model,bool? turned = null)
    {
        double wide;
        if (text == " ")
        {
            var face = setter.Face(format);
            wide = face.GlyphAdvance(face.GlyphFor(' '))*format.Size/face.UnitsPerEm+format.LetterSpacing;
        }
        else wide = Typesetter.Width(setter.Layout(text,format,1e6,wrap:false,turned));
        return wide*Stretch(model);
    }

    // A word that needs another font for some of its letters gets it as a whole, unless its look is what changes.
    void Unify()
    {
        for (int from = 0,to; from < atoms.Count; from = to)
        {
            to = from+1;
            if (atoms[from].Kind is Kind.Gap or Kind.Seam) continue;
            while (to < atoms.Count && atoms[to].Kind is Kind.Letter or Kind.Word) to++;
            var word = atoms.GetRange(from,to-from);
            if (!word.Exists(a => a.Format != null && Same(a.Look,a.Model)) || !word.Exists(a => a.Format == null) ||
                word.Exists(a => a.Own && (a.Fold || a.Text.Length == 0 || Symbolic(a.Model)) || !Same(a.Look,a.Model))) continue;
            atoms.RemoveRange(from,to-from);
            var rest = atoms.GetRange(from,atoms.Count-from);
            atoms.RemoveRange(from,rest.Count);
            for (int first = 0,behind; first < word.Count; first = behind)
            {
                var a = word[first];
                for (behind = first+1; behind < word.Count && word[behind].Model.Style == a.Model.Style && word[behind].Look == a.Look; behind++) { }
                Type(string.Concat(word.Skip(first).Take(behind-first).Select(w => w.Text)),a.Model,a.Own ? (a.Model.Mark,a.Model.Index) : a.Into,a.Look,set:true);
            }
            to = atoms.Count;
            atoms.AddRange(rest);
        }
    }

    // UAX #9. In which direction each part is read. New words are divided where it changes.
    void Direct()
    {
        mixed = atoms.Exists(a => a.Text.Any(TextEdit.Backwards));
        if (!mixed) return;
        string said = string.Concat(atoms.Select(a => a.Text));
        var known = paragraph.Lines.FindAll(l => l.Logical != null);
        backwards = known.Count != 0 ? 2*known.Count(l => l.Backwards) >= known.Count : said.EnumerateRunes().Select(r => Bidi.Classify(r.Value)).FirstOrDefault(t => t is Bidi.Type.L or Bidi.Type.R or Bidi.Type.AL) != Bidi.Type.L;
        var levels = Bidi.Levels(said,backwards);
        var all = atoms.ToArray();
        atoms.Clear();
        int at = 0;
        byte level = (byte)(backwards ? 1 : 0);
        foreach (var atom in all)
        {
            if (atom.Kind != Kind.Word || atom.Format == null)
            {
                if (atom.Text.Length != 0) level = levels[at];
                atom.Level = level;
                atoms.Add(atom);
                at += atom.Text.Length;
                continue;
            }
            for (int from = 0,to; from < atom.Text.Length; from = to)
            {
                level = levels[at+from];
                for (to = from+1; to < atom.Text.Length && levels[at+to] == level; to++) { }
                string part = atom.Text[from..to];
                double wide = Typed(part,atom.Format,atom.Model,(level & 1) != 0);
                atoms.Add(new(Kind.Word,atom.Model,part,-1) { Look = atom.Look, Format = atom.Format, Into = atom.Into, Width = wide, Reach = wide, Level = level });
            }
            at += atom.Text.Length;
        }
    }

    // What has other neighbors than before.
    void Note()
    {
        for (int i = 0; i < atoms.Count; i++)
            atoms[i].Fresh = atoms[i].Number < 0 || atoms[i].Number != (i == 0 ? 0 : atoms[i-1].Number < 0 ? -1 : atoms[i-1].Number+1);
    }

    // Parts of lines.

    Joint Divide()
    {
        var joint = new Joint();
        Segment? open = null;
        for (int from = 0,to; from < atoms.Count; from = to)
        {
            to = from+1;
            var atom = atoms[from];
            if (atom.Kind is Kind.Gap or Kind.Seam || atom.Fold)
            {
                if (atom.Fold) joint.Fold = atom;
                else if (atom.Kind == Kind.Gap) joint.Blanks.Add(atom);
                joint.Next = Math.Max(joint.Next,atom.Next);
                joint.Forced |= atom.Break;
                joint.Touched |= atom.Fresh;
                open = null;
                continue;
            }
            while (to < atoms.Count && atoms[to].Kind is Kind.Letter or Kind.Word && !atoms[to].Fold) to++;
            string word = string.Concat(atoms.Skip(from).Take(to-from).Select(a => a.Text));
            var ends = LineBreaker.Opportunities(word);
            bool address = word.Contains("://",StringComparison.Ordinal) || word.StartsWith("www.",StringComparison.OrdinalIgnoreCase) || word.Contains('@');
            int at = 0;
            for (int i = from; i < to; i++)
            {
                if (open == null || at > 0 && at <= ends.Length && ends[at-1])
                {
                    if (open != null) joint = new() { Weak = address };
                    joint.Touched |= atoms[i].Fresh;
                    segments.Add(open = new(joint));
                    joint = new();
                }
                else open.Touched |= atoms[i].Fresh;
                open.Atoms.Add(atoms[i]);
                open.Touched |= atoms[i].Kind == Kind.Word || atoms[i].Scale != 1;
                at += atoms[i].Text.Length;
            }
        }
        joint.Touched |= atoms.Count == 0 || atoms[^1].Number != (dots.Count != 0 ? dots[0].Number : pieces.Count)-1;
        return joint;
    }

    void Measure()
    {
        var starts = new Dictionary<Letter,int>();
        for (int i = 0; i < paragraph.Lines.Count; i++) starts[paragraph.Lines[i].Read.First(l => !l.Blank)] = i;
        for (int i = 0; i < segments.Count; i++)
        {
            var segment = segments[i];
            double at = 0;
            for (int k = 0; k < segment.Atoms.Count; k++)
            {
                var atom = segment.Atoms[k];
                if (k != 0) at += Between(segment.Atoms[k-1],atom);
                segment.Places.Add(at);
                segment.Width = Math.Max(segment.Width,at+atom.Reach);
                segment.Pen = at+atom.Width;
            }
            var first = segment.Atoms[0];
            if (first.Own && starts.TryGetValue(first.Model,out int line)) segment.Old = line;
            if (i == 0 || segment.Before.Next != 0) continue;
            var last = segments[i-1].Atoms[^1];
            if (last.Model.Line != first.Model.Line) continue;
            if (mixed)
            {
                if (!segment.Before.Touched && last.Own && first.Own && Math.Max(first.Model.From,last.Model.From)-Math.Min(first.Model.To,last.Model.To) is var gap && gap > -.1*first.Model.Size && gap < first.Model.Size) segment.Before.Own = gap;
            }
            else if (!segment.Before.Touched && last.Own && first.Own) segment.Before.Own = first.Model.From-segments[i-1].Atoms.Max(a => a.Model.To);
            // A new word begins as far away from the one before as the old one did.
            else if (!spread && segment.Before.Blanks.Count != 0 && last.Model != first.Model && last.Scale == 1 && first.Scale == 1 && last.Look?.Size == null && first.Look?.Size == null) segment.Before.Own = Before(first.Model);
        }
    }

    // The distance between a word and the one before it in its line.
    static double? Before(Letter letter)
    {
        var letters = letter.Line.Letters;
        int at = letters.IndexOf(letter), last = at-1;
        while (last >= 0 && letters[last].Blank) last--;
        return last >= 0 && letter.From-letters[last].To is var gap && gap > .1*letter.Size ? gap : null;
    }

    // How far the pen moves from one letter of a word to the next.
    double Between(Atom a,Atom b) => !mixed && a.Own && b.Own && !b.Fresh && a.Model.Line == b.Model.Line && a.Scale == b.Scale ? (b.Model.Along-a.Model.Along)*a.Scale : a.Width+Kerning(a,b);

    double Kerning(Atom a,Atom b)
    {
        if (a.Format != null || b.Format != null || a.Model.Style.Font != b.Model.Style.Font || a.Model.Size != b.Model.Size || a.Scale != b.Scale || a.Text.Length == 0 || b.Text.Length == 0) return 0;
        string first = a.Own ? a.Text : a.Text.EnumerateRunes().Last().ToString(), second = b.Own ? b.Text : b.Text.EnumerateRunes().First().ToString();
        return reading.Kerning(a.Model,first,second)*a.Model.Em*a.Scale;
    }

    // The usual width of what lies before a part that does not begin a line.
    double Natural(int i)
    {
        var joint = segments[i].Before;
        if (joint.Blanks.Count == 0) return joint.Own ?? segments[i-1].Pen-segments[i-1].Width+Kerning(segments[i-1].Atoms[^1],segments[i].Atoms[0]);
        var (before,after) = (segments[i-1].Atoms[^1].Model,segments[i].Atoms[0].Model);
        return Math.Max(joint.Blanks.Sum(b => Usual(b,joint.Blanks,before,after)),.1*after.Size);
    }

    // The width of a space among others. Where two of them have stood at the end of a line, one is enough within a line.
    double Usual(Atom blank,List<Atom> blanks,Letter before,Letter after)
    {
        if (blank.Break || blank.Silent && (blank != blanks[0] || blanks.Exists(b => !b.Silent))) return 0;
        double usual = blank.Format != null ? blank.Width : reading.Gap(paragraph,before.Size > after.Size ? before : after)*blank.Scale;
        return blank.Own && blank.Reach > 1.6*usual ? blank.Reach : usual;
    }

    double Distance(int i,int row,double end)
    {
        var joint = segments[i].Before;
        double usual = (spread && joint.Blanks.Count != 0 ? Natural(i) : joint.Own ?? Natural(i))*Scale;
        return Holds(joint,row) ? Math.Max(joint.Stop!.Value.At-end,usual) : usual;
    }

    static bool Holds(Joint joint,int row) => joint.Stop?.Line == row;

    static bool Stretches(Joint joint,int row) => joint.Blanks.Count != 0 && !Holds(joint,row);

    // Lines.

    double left, right;

    double Start(int row) => row == 0 ? paragraph.Lines[0].From : paragraph.Uneven ? paragraph.Lines[Math.Min(row,paragraph.Lines.Count-1)].From : left;

    // What stands beside the lines of the paragraph can leave less room for some of them.
    double End(int row) => row < paragraph.Lines.Count && !spread && right < PageReading.Unlimited ? Math.Min(right,reading.Obstacle(paragraph.Lines[row])) : right;

    double Room(int row) => paragraph.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify ? End(row)-Start(row) : right-left;

    /// <summary>Put everything into lines.</summary>
    /// <param name="scale">How large everything is, compared with how it was.</param>
    /// <param name="wrap">Whether lines are broken where it is necessary, or where they have been broken before.</param>
    internal void Set(double scale,bool wrap)
    {
        (Scale,Overfull) = (scale,false);
        Rows.Clear();
        foreach (var atom in Atoms) (atom.Shown,atom.Row) = (false,0);
        (left,right) = reading.Bounds(paragraph,wrap);
        dots.RemoveAll(d => !d.Own);
        if (dots.Count != 0) right = Math.Min(right,paragraph.Lines[^1].To-(endingWidth+dots[0].Model.Size)*scale);
        for (int first = 0; first < segments.Count;)
        {
            int old = scale == 1 ? segments[first].Old : -1, behind = old < 0 ? -1 : Kept(first,old);
            if (behind < 0) (old,behind) = (-1,Fill(first,Rows.Count,wrap));
            Rows.Add(new(first,behind,old));
            first = behind;
        }
        Place();
        Level();
        if (dots.Count != 0 && Rows.Count != 0) PlaceEnding();
    }

    void PlaceEnding()
    {
        var line = paragraph.Lines[^1];
        int row = Rows.Count-1;
        var letters = dots.Select(d => d.Model).ToArray();
        double end = Rows[row].To, start = line.To-endingWidth*Scale, size = letters[0].Size, at = start;
        for (int i = 0; i < ending.Count; i++)
        {
            (ending[i].Shown,ending[i].Row,ending[i].At) = (true,row,at);
            if (i+1 < ending.Count) at += Between(ending[i],ending[i+1])*Scale;
        }
        // The dots of all entries stand below each other. So they stay where they are, or go away, and new ones follow their pattern.
        double pitch = letters.Length > 1 ? letters.Zip(letters.Skip(1),(a,b) => b.Along-a.Along).Order().ElementAt((letters.Length-1)/2) : letters[0].Step;
        var before = line.Letters.Take(line.Letters.IndexOf(letters[0])).LastOrDefault(l => !l.Blank);
        double near = Math.Clamp(before == null ? 0 : letters[0].From-before.To,.1*size,pitch), after = Math.Min(.1*size,Math.Max(0,start-letters[^1].To));
        foreach (var dot in dots)
            if (dot.Model.From >= end+near-.01 && dot.Model.To <= start-after+.01 || dots.Count(d => d.Shown) == 0 && end == line.To) (dot.Shown,dot.Row,dot.At) = (true,row,dot.Model.Along);
        var model = letters[0];
        double first = dots.Find(d => d.Shown)?.At ?? letters[^1].Along, last = dots.FindLast(d => d.Shown)?.At ?? first;
        if (pitch < .05*size) return;
        var more = new List<Atom>();
        for (double x = first-pitch; x >= end+near && more.Count < 1000; x -= pitch) More(x);
        for (double x = last+pitch; x+model.Advance <= start-after && more.Count < 1000; x += pitch) More(x);
        dots.AddRange(more);

        void More(double x) => more.Add(new(Kind.Word,model,model.Text,-1)
        {
            Codes = [new(model.Mark.Bytes[model.Traced.At..(model.Traced.At+model.Traced.Length)],model.Traced.Back,0)], Into = (model.Mark,model.Index),
            Width = model.Step, Reach = model.Advance, Shown = true, Row = row, At = x
        });
    }

    // The end of a line in which nothing has changed. None if something has, or if what follows it could now have room in it.
    int Kept(int first,int line)
    {
        int behind = first+1;
        while (behind < segments.Count && segments[behind].Old != line+1)
        {
            if (segments[behind].Touched || segments[behind].Before.Touched || segments[behind].Old >= 0) return -1;
            behind++;
        }
        if (segments[first].Touched || behind == segments.Count && line+1 < paragraph.Lines.Count) return -1;
        return behind == segments.Count ? tail.Touched ? -1 : behind : segments[behind].Touched || segments[behind].Before.Touched ? -1 : behind;
    }

    int Fill(int first,int row,bool wrap)
    {
        double room = Room(row), wide = segments[first].Width*Scale, spare = 0;
        int i = first+1;
        for (; i < segments.Count; i++)
        {
            var (segment,joint) = (segments[i],segments[i].Before);
            if (joint.Forced) break;
            double way = Distance(i,row,Start(row)+wide), next = wide+way+segment.Width*Scale;
            if (!wrap)
            {
                if (joint.Next != 0) break;
            }
            else
            {
                // The spaces of a line that goes from edge to edge can be a little narrower than usual, but not to get a word from the next line.
                double less = spread && Stretches(joint,row) ? spare+.2*way : spare;
                if (next > room+(joint.Next != 0 ? Math.Min(.2,.01*paragraph.Lines[0].Size) : less+Tolerance(room))) break;
                if (joint.Next != 0 && Unforced(joint.Next,room-wide,room)) break;
                spare = less;
            }
            wide = next;
        }
        if (i == segments.Count || !segments[i].Before.Weak) return i;
        int begin = i;
        while (begin > first && segments[begin].Before.Weak) begin--;
        return begin == first ? i : begin;
    }

    // New letters are not precisely as wide as the ones before. The words of a line stay together nevertheless.
    double Tolerance(double room) => Math.Max(Math.Min(.5,.03*paragraph.Lines[0].Size),Math.Min(.01*room,.3*paragraph.Lines[0].Size));

    // Whether a line has ended although there was room for what follows it, so that it should end there again.
    bool Unforced(int next,double rest,double room)
    {
        var line = paragraph.Lines[next-1];
        double before = Room(next-1)-(line.To-line.From);
        return reading.Follower(line,paragraph.Lines[next]) <= before && rest <= before+.15*room;
    }

    void Place()
    {
        for (int r = 0; r < Rows.Count; r++)
        {
            var row = Rows[r];
            var after = row.Behind < segments.Count ? segments[row.Behind].Before : tail;
            if (row.Old >= 0)
            {
                var line = paragraph.Lines[row.Old];
                (row.From,row.To) = (line.From,line.To);
                for (int i = row.First; i < row.Behind; i++)
                {
                    if (i != row.First)
                    {
                        foreach (var blank in segments[i].Before.Blanks) Stand(blank,r,blank.Own ? blank.Model.Along : segments[i-1].Atoms[^1].Model.To);
                        if (segments[i].Before.Fold is { } inner) Stand(inner,r,inner.Model.Along);
                    }
                    foreach (var atom in segments[i].Atoms) Stand(atom,r,atom.Model.Along);
                }
                foreach (var blank in after.Blanks) Stand(blank,r,blank.Own ? blank.Model.Along : line.To);
                if (after.Fold is { } fold) Stand(fold,r,fold.Model.Along);
                continue;
            }
            if (mixed)
            {
                Arrange(r,row,after);
                continue;
            }
            double wide = segments[row.First].Width*Scale;
            // Only what stands behind the last fixed place can be stretched.
            int gaps = 0, seams = 0, held = row.First;
            for (int i = row.First+1; i < row.Behind; i++)
            {
                wide += Distance(i,r,Start(r)+wide)+segments[i].Width*Scale;
                if (Holds(segments[i].Before,r)) (gaps,seams,held) = (0,0,i);
                else if (Stretches(segments[i].Before,r)) gaps++;
                else seams++;
            }
            double room = Room(r), at = paragraph.Alignment switch { PdfTextAlignment.Center => (left+right-wide)/2, PdfTextAlignment.Right => right-wide, _ => Start(r) }, more = 0, apart = 0;
            if (Filled(row,after,wide,room))
            {
                double size = paragraph.Lines[^1].Size;
                if (gaps != 0 && ((room-wide)/gaps < size || seams == 0)) more = (room-wide)/gaps;
                else if (gaps+seams != 0 && (room-wide)/(gaps+seams) < size) more = apart = (room-wide)/(gaps+seams);
            }
            row.From = at;
            for (int i = row.First; i < row.Behind; i++)
            {
                var (segment,joint) = (segments[i],segments[i].Before);
                if (i != row.First)
                {
                    var before = segments[i-1];
                    Hang(joint.Blanks,r,at+before.Pen*Scale);
                    double end = at+before.Width*Scale;
                    at = end+Distance(i,r,end)+(i <= held ? 0 : Stretches(joint,r) ? more : apart);
                }
                for (int k = 0; k < segment.Atoms.Count; k++) Stand(segment.Atoms[k],r,at+segment.Places[k]*Scale);
            }
            var final = segments[row.Behind-1];
            row.To = at+final.Width*Scale;
            if (after.Fold is { } hyphen)
            {
                Stand(hyphen,r,at+(hyphen.Fresh ? final.Pen : final.Places[^1]+hyphen.Model.Along-final.Atoms[^1].Model.Along)*Scale);
                row.To = Math.Max(row.To,hyphen.At+hyphen.Reach*Scale);
            }
            Hang(after.Blanks,r,at+final.Pen*Scale);
            Limit(r,row,room);
        }
        // Spaces before the first word.
        if (segments.Count != 0)
            foreach (var blank in segments[0].Before.Blanks) Stand(blank,0,blank.Own ? blank.Model.Along : Rows[0].From);
    }

    void Hang(List<Atom> blanks,int r,double at)
    {
        foreach (var blank in blanks)
        {
            Stand(blank,r,at);
            at += blank.Width*Scale;
        }
    }

    static void Stand(Atom atom,int r,double at) => (atom.Shown,atom.Row,atom.At) = (true,r,at);

    void Limit(int r,Row row,double room)
    {
        double allowed = (paragraph.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify ? End(r) : right)+Math.Max(.5,Tolerance(room));
        if (row.To > allowed || paragraph.Alignment is PdfTextAlignment.Center or PdfTextAlignment.Right && row.From < left-.5) Overfull = true;
    }

    // Whether a line goes from edge to edge. The last one only does if the one before did, because the text goes on elsewhere.
    bool Filled(Row row,Joint after,double wide,double room)
    {
        if (!spread) return false;
        if (row.Behind < segments.Count) return !after.Forced;
        var last = paragraph.Lines[^1];
        return paragraph.Lines.Count > 1 && Math.Abs(backwards ? last.From-left : last.To-right) < .1*last.Size && wide > .85*room;
    }

    // UAX #9, L2. Words stand in the order in which they are read, or the other way around.
    void Arrange(int r,Row row,Joint after)
    {
        var parts = new List<Atom>();
        for (int i = row.First; i < row.Behind; i++)
        {
            if (i != row.First) parts.AddRange(segments[i].Before.Blanks);
            parts.AddRange(segments[i].Atoms);
        }
        if (after.Fold is { } fold) parts.Add(fold);
        var order = Bidi.Reorder(parts.ConvertAll(p => p.Level));
        int gaps = 0;
        double room = Room(r), wide = Go(0,0,false), more = Filled(row,after,wide,room) && gaps != 0 && (room-wide)/gaps is var each && each < paragraph.Lines[^1].Size ? each : 0;
        wide += gaps*more;
        row.From = paragraph.Alignment switch
        {
            PdfTextAlignment.Center => (left+right-wide)/2, PdfTextAlignment.Right => right-wide, PdfTextAlignment.Justify when backwards => End(r)-wide, _ => Start(r)
        };
        row.To = Go(row.From,more,true);
        Hang(after.Blanks,r,backwards ? row.From-after.Blanks.Sum(b => b.Width)*Scale : row.To);
        Limit(r,row,room);

        double Go(double at,double more,bool stand)
        {
            Atom? last = null;
            var blanks = new List<Atom>();
            double end = at;
            gaps = 0;
            foreach (int k in order)
            {
                var atom = parts[k];
                if (atom.Kind == Kind.Gap)
                {
                    blanks.Add(atom);
                    continue;
                }
                double next = at+(last?.Width ?? 0)*Scale;
                foreach (var blank in blanks)
                {
                    if (stand) Stand(blank,r,next);
                    next += (last == null ? blank.Width : Usual(blank,blanks,last.Model,atom.Model))*Scale;
                }
                if (blanks.Exists(b => !b.Break) && last != null)
                {
                    gaps++;
                    next += more;
                    // What stands behind a number stays as far away from it as it was.
                    if (!spread && (atom.Level & 1) == 0 && last.Model != atom.Model && last.Model.Line == atom.Model.Line && last.Scale == 1 && atom.Scale == 1 && Before(atom.Model) is double gap) next = Math.Max(next,at+(last.Reach+gap)*Scale);
                }
                at = last != null && (blanks.Count == 0 || !spread) && Neighbors(last,atom) ? at+(atom.Model.Along-last.Model.Along)*atom.Scale*Scale : next;
                if (stand) Stand(atom,r,at);
                end = Math.Max(end,at+atom.Reach*Scale);
                last = atom;
                blanks.Clear();
            }
            return end;
        }
    }

    // Whether two letters have stood beside each other.
    static bool Neighbors(Atom a,Atom b)
    {
        if (!a.Own || !b.Own || a.Scale != b.Scale || a.Model.Line != b.Model.Line) return false;
        var letters = a.Model.Line.Letters;
        int from = letters.IndexOf(a.Model), to = letters.IndexOf(b.Model);
        for (int i = Math.Min(from,to)+1; i < Math.Max(from,to); i++)
            if (!letters[i].Blank) return false;
        return true;
    }

    void Level()
    {
        var lines = paragraph.Lines;
        var first = lines[0];
        double step = reading.Step(paragraph);
        double Was(int row) => row < lines.Count ? lines[row].Level : lines[^1].Level-(row-lines.Count+1)*step;
        // Larger letters need more room above their line.
        var sizes = Rows.Select(r => segments.Skip(r.First).Take(r.Behind-r.First).SelectMany(s => s.Atoms).Aggregate((Now:0d,Before:0d),(most,a) =>
            (Math.Max(most.Now,a.Model.Size*(a.Look?.Size is double size ? size/a.Model.Size : 1)),Math.Max(most.Before,a.Model.Size)))).Select(s => s.Before > 0 ? s.Now/s.Before : 1).ToArray();
        for (int r = 0; r < Rows.Count; r++)
        {
            double larger = Math.Abs(sizes[r]-1) < .02 ? 1 : sizes[r];
            Rows[r].Level = r == 0 ? first.Level+(1-Scale*larger)*first.Above : Rows[r-1].Level-(Was(r-1)-Was(r))*Scale*larger;
        }
        double depth = lines[^1].Level+lines[^1].Below;
        Growth = Rows.Count == 0 ? -(first.Level+first.Above-depth) : depth-(Rows[^1].Level+lines[^1].Below*Scale);
        if (Math.Abs(Growth) < 1e-6) Growth = 0;
    }

    /// <summary>Where the letters stand that belong to something, one place for each line.</summary>
    internal IEnumerable<(Row Row,double From,double To)> Extents(Func<Atom,bool> belongs)
    {
        for (int r = 0; r < Rows.Count; r++)
        {
            double from = 0, to = double.NaN;
            foreach (var atom in Atoms.Where(a => a.Shown && a.Row == r && a.Kind is Kind.Letter or Kind.Word).OrderBy(a => a.At))
            {
                double end = atom.At+atom.Reach*Scale;
                if (belongs(atom)) (from,to) = double.IsNaN(to) ? (atom.At,end) : (from,Math.Max(to,end));
                else if (!double.IsNaN(to))
                {
                    yield return (Rows[r],from,to);
                    to = double.NaN;
                }
            }
            if (!double.IsNaN(to)) yield return (Rows[r],from,to);
        }
    }
}
