using System.Globalization;
using System.Text;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

/// <summary>14.6. Which part of the document each piece of a page belongs to that the graphics backend has written. Its program has a
/// figure where a part begins, whose corners hold the number of the part (see Skia.TagMarks). The figures go, and marks come.</summary>
sealed class PageMarks
{
    enum Kind : byte { Other, Save, Restore, Color, State, Paint }
    readonly record struct Line(int Start,int End,Kind Kind);
    // The program continues behind Until where it has come to At, and in between stands a mark: the number of the piece that begins,
    // or one of those below.
    readonly record struct Edit(int At,int Until,int Mark);
    const int Nothing = -1, Ending = -2, Decoration = -3;
    // The states a program can save within each other, and a reader has to restore (annex C).
    const int MostStates = 512;

    /// <summary>What comes between two things that are drawn: where it starts, the ends of the lines that restore a state and then of
    /// those that save one. What was saved and restored again without a drawing is not among them.</summary>
    sealed record Gap(int Start,int[] Restores,int[] Saves,int Low)
    {
        /// <summary>The first place behind the last drawing with only so many states saved.</summary>
        internal int Leaving(int depth) => Low+Restores.Length == depth ? Start : Restores[Low+Restores.Length-depth-1];
        /// <summary>The last place before the next drawing with only so many.</summary>
        internal int Entering(int depth) => depth == Low ? Restores is [..,var last] ? last : Start : Saves[depth-Low-1];
    }

    readonly List<Edit> edits = [];
    readonly List<TagKey> contents = [];
    // What each drawing is made with: text, a form or a picture by its name, or anything else.
    readonly List<string?> means = [];
    const string Texts = "";
    readonly List<(int First,int Last)> pieces = [];

    /// <summary>The parts of the document the pieces of the page belong to, by the numbers of the pieces.</summary>
    internal IReadOnlyList<TagKey> Contents => contents;

    /// <summary>Whether a piece has text in it.</summary>
    /// <param name="form">Whether a form or a picture of the page has some.</param>
    internal bool Speaks(int piece,Func<string,bool> form)
    {
        var (first,last) = pieces[piece];
        for (int i = first; i <= last; i++)
            if (means[i] is { } name && (name == Texts || form(name))) return true;
        return false;
    }

    /// <param name="program">The page's program, each operator at the end of a line as the backend writes it.</param>
    /// <param name="keys">The parts of the document by the numbers in the figures. The first stands for what comes before any figure.</param>
    /// <param name="masking">The names of the graphics states with a soft mask, which no other state replaces.</param>
    internal PageMarks(ReadOnlySpan<byte> program,IReadOnlyList<TagKey> keys,IReadOnlySet<string> masking,CancellationToken token = default)
    {
        var paints = new List<TagKey>();
        var gaps = new List<Gap>();
        // The lines since the last drawing, without those that have no effect.
        var lines = new List<Line>();
        // The color and the state of each level, as the backend counts them.
        var states = new Stack<(byte[]? Color,byte[]? State)>([default]);
        var now = keys[0];
        int start = 0;
        for (int at = 0, end; at < program.Length; at = end)
        {
            end = Next(program,at);
            var text = Text(program,at,end);
            if (text.SequenceEqual("BT"u8))
            {
                // A text is one drawing, unless all of its letters have been left out because nobody would see them.
                bool shown = false;
                while (end < program.Length)
                {
                    int from = end;
                    end = Next(program,from);
                    var part = Text(program,from,end);
                    if (part.SequenceEqual("ET"u8)) break;
                    shown |= part.EndsWith("Tj"u8) || part.EndsWith("TJ"u8);
                }
                if (!shown)
                {
                    lines.Add(new(at,end,Kind.Other));
                    continue;
                }
                Paint(program,end);
                means.Add(Texts);
                continue;
            }
            if (text.EndsWith(" m"u8) && Figure(program,at,out int number,out int behind))
            {
                token.ThrowIfCancellationRequested();
                edits.Add(new(at,behind,Nothing));
                if (number < keys.Count) now = keys[number];
                end = behind;
                continue;
            }
            var line = new Line(at,end,KindOf(text,masking));
            switch (line.Kind)
            {
                case Kind.Paint:
                    Paint(program,end);
                    means.Add(text.EndsWith(" Do"u8) && text[0] == '/' ? Encoding.Latin1.GetString(text[1..^3]) : null);
                    break;
                case Kind.Restore:
                    // What has been set since the state was saved is gone without a use.
                    int saved = lines.FindLastIndex(l => l.Kind == Kind.Save), kept = saved >= 0 ? saved : lines.FindLastIndex(l => l.Kind == Kind.Restore)+1;
                    for (int i = kept; i < lines.Count; i++) Drop(lines[i]);
                    lines.RemoveRange(kept,lines.Count-kept);
                    if (saved >= 0) Drop(line);
                    else lines.Add(line);
                    break;
                case Kind.Color or Kind.State:
                    for (int i = lines.Count-1; i >= 0 && lines[i].Kind is not (Kind.Save or Kind.Restore); i--)
                        if (lines[i].Kind == line.Kind) { Drop(lines[i]); lines.RemoveAt(i); break; }
                    lines.Add(line);
                    break;
                default:
                    lines.Add(line);
                    break;
            }
        }
        Close(program);
        Mark(paints,gaps);
        // Those at one place stay in their order.
        edits = [.. edits.OrderBy(e => e.At)];

        void Drop(Line line) => edits.Add(new(line.Start,line.End,Nothing));

        void Paint(ReadOnlySpan<byte> program,int end)
        {
            Close(program);
            paints.Add(now);
            start = end;
        }

        void Close(ReadOnlySpan<byte> program)
        {
            var (restores,saves) = (new List<int>(),new List<int>());
            foreach (var line in lines)
                switch (line.Kind)
                {
                    case Kind.Save:
                        if (states.Count > MostStates) throw new InvalidDataException("Unexpected PDF export graphics states.");
                        states.Push(states.Peek());
                        saves.Add(line.End);
                        break;
                    case Kind.Restore:
                        states.Pop();
                        if (states.Count == 0) throw new InvalidDataException("Unexpected PDF export graphics states.");
                        restores.Add(line.End);
                        break;
                    case Kind.Color or Kind.State:
                        // What is set already does not have to be set again.
                        var own = Text(program,line.Start,line.End);
                        var (color,state) = states.Pop();
                        if (own.SequenceEqual(line.Kind == Kind.Color ? color : state)) Drop(line);
                        else if (line.Kind == Kind.Color) color = own.ToArray();
                        else state = own.ToArray();
                        states.Push((color,state));
                        break;
                }
            gaps.Add(new(start,[.. restores],[.. saves],states.Count-1-saves.Count));
            lines.Clear();
        }
    }

    // 14.6.1. Each mark ends in the state it begins in, so that it holds whole drawings with what they need. A part whose drawings do not
    // allow that has several pieces.
    void Mark(List<TagKey> paints,List<Gap> gaps)
    {
        for (int first = 0; first < paints.Count;)
        {
            int last = first, inner = int.MaxValue, before = gaps[first].Low, depth = Math.Max(before,gaps[first+1].Low);
            for (int i = first; ; i++)
            {
                int low = gaps[i+1].Low;
                if (low <= inner) (last,depth) = (i,Math.Max(before,low));
                inner = Math.Min(inner,low);
                if (i+1 == paints.Count || paints[i+1] != paints[first] || inner < before) break;
            }
            bool content = paints[first].Owner != null;
            edits.Add(new(gaps[first].Entering(depth),0,content ? contents.Count : Decoration));
            if (content)
            {
                contents.Add(paints[first]);
                pieces.Add((first,last));
            }
            edits.Add(new(gaps[last+1].Leaving(depth),0,Ending));
            first = last+1;
        }
    }

    /// <summary>The program with the marks in it.</summary>
    /// <param name="roles">What the element of the document's structure is that holds a piece, by the number of the piece. Where there is
    /// none, the piece only decorates the page.</param>
    internal byte[] Write(ReadOnlySpan<byte> program,IReadOnlyList<string?> roles)
    {
        using var output = new MemoryStream(program.Length+1024);
        int at = 0;
        foreach (var edit in edits)
        {
            if (edit.At > at)
            {
                output.Write(program[at..edit.At]);
                at = edit.At;
            }
            at = Math.Max(at,edit.Until);
            if (edit.Mark == Nothing) continue;
            if (edit.At > 0 && program[edit.At-1] is not (10 or 13)) output.WriteByte(10);
            if (edit.Mark == Ending) output.Write("EMC\n"u8);
            else if (edit.Mark == Decoration || roles[edit.Mark] is not { } role) output.Write("/Artifact BMC\n"u8);
            else output.Write(Encoding.ASCII.GetBytes(string.Create(CultureInfo.InvariantCulture,$"/{role} <</MCID {edit.Mark}>> BDC\n")));
        }
        output.Write(program[at..]);
        return output.ToArray();
    }

    static int Next(ReadOnlySpan<byte> program,int at) => program[at..].IndexOf((byte)10) is >= 0 and var length ? at+length+1 : program.Length;

    static ReadOnlySpan<byte> Text(ReadOnlySpan<byte> program,int start,int end) => program[start..end].Trim(" \r\n"u8);

    static Kind KindOf(ReadOnlySpan<byte> line,IReadOnlySet<string> masking)
    {
        int space = line.LastIndexOf((byte)' ');
        var name = line[(space+1)..];
        if (name.Length is 0 or > 3) return Kind.Other;
        if (space < 0 && name.SequenceEqual("q"u8)) return Kind.Save;
        if (space < 0 && name.SequenceEqual("Q"u8)) return Kind.Restore;
        if (name.SequenceEqual("rg"u8) || name.SequenceEqual("scn"u8)) return Kind.Color;
        if (name.SequenceEqual("gs"u8))
            return line[0] == '/' && !masking.Contains(Encoding.Latin1.GetString(line[1..space])) ? Kind.State : Kind.Other;
        return name[0] switch
        {
            (byte)'f' or (byte)'B' or (byte)'b' => name.Length == 1 || name.Length == 2 && name[1] == '*',
            (byte)'F' or (byte)'S' or (byte)'s' => name.Length == 1 || name.SequenceEqual("sh"u8),
            (byte)'D' => name.SequenceEqual("Do"u8),
            _ => false
        } ? Kind.Paint : Kind.Other;
    }

    // Four corners and the way back to the first, filled: see Skia.TagMarks for what they say.
    static bool Figure(ReadOnlySpan<byte> program,int at,out int number,out int behind)
    {
        (number,behind) = (0,at);
        Span<double> x = stackalloc double[5], y = stackalloc double[5];
        for (int i = 0; i < 5; i++)
        {
            if (behind >= program.Length) return false;
            int end = Next(program,behind);
            var line = Text(program,behind,end);
            if (!line.EndsWith(i == 0 ? " m"u8 : " l"u8)) return false;
            line = line[..^2];
            int space = line.IndexOf((byte)' ');
            if (space <= 0 || !Number(line[..space],out x[i]) || !Number(line[(space+1)..],out y[i])) return false;
            behind = end;
        }
        foreach (var rest in (ReadOnlySpan<byte>)"hf"u8)
        {
            if (behind >= program.Length) return false;
            int end = Next(program,behind);
            if (Text(program,behind,end) is not [var only] || only != rest) return false;
            behind = end;
        }
        double unit = y[1]-y[0];
        if (x[4] != x[0] || y[4] != y[0] || !(unit > 0) || Math.Abs(Math.Log2(unit)-Math.Round(Math.Log2(unit))) > 0.02) return false;
        unit = Math.Pow(2,Math.Round(Math.Log2(unit)));
        // How many units a corner is from the first one, less what it is at least.
        static int Units(double way,double unit,int least) =>
            Math.Round(way/unit) is var units && Math.Abs(way/unit-units) < 0.05 && units >= least && units < least+128 ? (int)units-least : -1;
        int low = Units(x[2]-x[0],unit,9), middle = Units(y[2]-y[0],unit,3), high = Units(x[3]-x[0],unit,1);
        if (Units(x[1]-x[0],unit,5) != 0 || low < 0 || middle < 0 || high < 0 || Units(y[3]-y[0],unit,131) != 0) return false;
        number = low|middle<<7|high<<14;
        return true;
    }

    static bool Number(ReadOnlySpan<byte> text,out double value) =>
        double.TryParse(text,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out value);
}
