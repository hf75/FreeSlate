using System.Text;

namespace FreeSlate.Pdf;

/// <summary>A piece of text that stands by itself on its line: gaps wider than those between words are on both its sides.</summary>
sealed class TextPiece(string text, double left, double right, double baseline, double size)
{
    /// <summary>What stands where a picture is.</summary>
    public const string Picture = "[image]";

    public string Text { get; private set; } = text;
    public double Left { get; private set; } = left;
    public double Right { get; private set; } = right;
    public double Baseline { get; } = baseline;
    public double Size { get; } = size;
    public double Top { get; init; } = baseline - 0.72 * size;
    public double Bottom { get; init; } = baseline + 0.21 * size;
    public double Middle => (Top + Bottom) / 2;

    /// <summary>Whether its letters are all of one width, where the gaps between words are wide too.</summary>
    public bool IsTyped { get; init; }

    /// <summary>Whether points lead to it, as to the number of a page.</summary>
    public bool IsLed { get; init; }

    // Measured with Helvetica, Times and Courier in sizes 10 and 20 (the questions m/sources-pdf.txt).
    /// <summary>The widest gap that belongs to a text, by the size of its letters and the width of the space in it, if there is one.</summary>
    static double Widest(double size, bool isTyped, double space = 0) => Math.Max((isTyped ? 0.75 : 0.45) * size, 1.25 * space);

    const double Space = 0.15;

    /// <summary>The texts of a page, piece by piece. Letters come in any order; what is written twice counts once.</summary>
    /// <param name="glyphs">The page's letters.</param>
    /// <param name="spaces">Whether a gap as wide as a space is one also where no sign says so.</param>
    /// <param name="borders">The lines and sides of boxes down the page: no text goes over one.</param>
    public static List<TextPiece> Read(IReadOnlyList<PdfGlyph> glyphs, bool spaces, List<PageRule> borders)
    {
        var letters = new List<PdfGlyph>();
        var pieces = new List<TextPiece>();
        for (var i = 0; i < glyphs.Count; i++)
        {
            var glyph = glyphs[i];
            if (!double.IsFinite(glyph.X + glyph.Y + glyph.AdvanceX + glyph.AdvanceY) || glyph.FontSize <= 0 || glyph.Text.Length == 0)
                continue;
            if (Math.Abs(glyph.AdvanceY) <= 0.05 * Math.Abs(glyph.AdvanceX) || glyph.AdvanceY == 0)
                letters.Add(glyph);
            else
                i = Turned(glyphs, i, pieces);
        }
        letters.Sort((a, b) => a.Y != b.Y ? a.Y.CompareTo(b.Y) : a.X.CompareTo(b.X));
        for (var from = 0; from < letters.Count;)
        {
            var to = from + 1;
            while (to < letters.Count && letters[to].Y - letters[from].Y <= Math.Max(0.3, 0.05 * letters[from].FontSize))
                to++;
            Line([.. letters[from..to].OrderBy(l => l.X)], letters, spaces, borders, pieces);
            from = to;
        }
        return Marked(pieces);
    }

    /// <summary>Letters one after the other up or down the page are a piece as wide as they are high.</summary>
    static int Turned(IReadOnlyList<PdfGlyph> glyphs, int at, List<TextPiece> pieces)
    {
        var first = glyphs[at];
        var (text, last) = (new StringBuilder(), at);
        for (var i = at; i < glyphs.Count; i++)
        {
            var glyph = glyphs[i];
            var before = glyphs[last];
            if (glyph.AdvanceY * first.AdvanceY <= 0 || Math.Abs(glyph.X - first.X) > 0.3 * first.FontSize || Math.Abs(glyph.Y - before.Y - (i == at ? 0 : before.AdvanceY)) > first.FontSize)
                break;
            text.Append(glyph.Text);
            last = i;
        }
        if (text.ToString().Trim() is { Length: > 0 } said)
        {
            var end = glyphs[last].Y + glyphs[last].AdvanceY;
            var isUp = first.AdvanceY < 0;
            pieces.Add(new TextPiece(said, isUp ? first.X - 0.75 * first.FontSize : first.X - 0.2 * first.FontSize, isUp ? first.X + 0.2 * first.FontSize : first.X + 0.75 * first.FontSize,
                Math.Max(first.Y, end), first.FontSize) { Top = Math.Min(first.Y, end), Bottom = Math.Max(first.Y, end) });
        }
        return last;
    }

    static void Line(PdfGlyph[] letters, List<PdfGlyph> all, bool spaces, List<PageRule> borders, List<TextPiece> pieces)
    {
        var text = new StringBuilder();
        var (left, right, size, space, isTyped, y) = (0.0, 0.0, 0.0, 0.0, false, 0.0);
        PdfGlyph? before = null;
        var (leaders, isLed) = (Leaders(letters), false);
        foreach (var letter in letters)
        {
            if (leaders.Contains(letter))
            {
                End();
                (before, isLed) = (null, true);
                continue;
            }
            if (string.IsNullOrWhiteSpace(letter.Text))
            {
                space = text.Length > 0 ? Math.Max(space, Math.Abs(letter.AdvanceX)) : 0;
                continue;
            }
            var (from, to) = (Math.Min(letter.X, letter.X + letter.AdvanceX), Math.Max(letter.X, letter.X + letter.AdvanceX));
            // Bold letters some programs make by writing them twice.
            if (before != null && letter.Text == before.Text && Math.Abs(letter.X - before.X) < 0.25 * Math.Max(1, letter.AdvanceX))
                continue;
            if (text.Length > 0)
            {
                var most = Math.Max(size, letter.FontSize);
                var gap = from - right;
                if (gap >= Widest(most, isTyped, space) || gap > Space * most && HoldsMark(right, from, most) || borders.Exists(b => b.At > (left + right) / 2 && b.At >= right - 0.1 * most && b.At <= from + 0.1 * most && b.From < y - 0.3 * most && b.To > y - 0.3 * most))
                    End();
                else if (space > 0 || spaces && gap > Space * most)
                    text.Append(' ');
            }
            if (text.Length == 0)
                (left, right, size, isTyped, y) = (from, to, letter.FontSize, letter.Font is { Proportional: false }, letter.Y);
            text.Append(letter.Text);
            (right, size, space, before) = (Math.Max(right, to), Math.Max(size, letter.FontSize), 0, letter);
        }
        End();

        // Whether a smaller letter stands in a gap, higher or lower than the others.
        bool HoldsMark(double from, double to, double most)
            => all.Exists(l => l.FontSize < 0.85 * most && l.Y != y && l.Y > y - 0.75 * most && l.Y < y + 0.45 * most && l.X >= from - 0.1 * most && l.X + l.AdvanceX <= to + 0.1 * most && !string.IsNullOrWhiteSpace(l.Text));

        void End()
        {
            if (text.Length > 0)
                pieces.Add(new TextPiece(Ordered(text.ToString()), left, right, y, size) { IsTyped = isTyped, IsLed = isLed });
            isLed &= text.Length == 0;
            text.Clear();
            space = 0;
        }
    }

    /// <summary>The points that lead from a text to the number of its page: five or more in a row.</summary>
    static HashSet<PdfGlyph> Leaders(PdfGlyph[] letters)
    {
        var (leaders, run) = (new HashSet<PdfGlyph>(ReferenceEqualityComparer.Instance), new List<PdfGlyph>());
        foreach (var letter in letters)
        {
            if (letter.Text == ".")
                run.Add(letter);
            else if (!string.IsNullOrWhiteSpace(letter.Text))
                Take();
        }
        Take();
        return leaders;

        void Take()
        {
            if (run.Count >= 5)
                leaders.UnionWith(run);
            run.Clear();
        }
    }

    /// <summary>Letters of scripts that go to the left stand from left to right on a page: their stretches are turned round.</summary>
    static string Ordered(string text)
    {
        if (!text.Any(IsLeftward))
            return text;
        var letters = text.ToCharArray();
        for (var from = 0; from < letters.Length; from++)
        {
            if (!IsLeftward(letters[from]))
                continue;
            var to = from;
            for (var i = from; i < letters.Length && (IsLeftward(letters[i]) || !char.IsLetterOrDigit(letters[i])); i++)
            {
                if (IsLeftward(letters[i]))
                    to = i;
            }
            Array.Reverse(letters, from, to - from + 1);
            from = to;
        }
        return new string(letters);
    }

    static bool IsLeftward(char letter) => letter is >= '\u0590' and <= '\u08FF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFC';

    /// <summary>Smaller letters above or below the line belong to the text they follow, as ^{1} or _{1}, and it may go on behind them.</summary>
    static List<TextPiece> Marked(List<TextPiece> pieces)
    {
        var small = pieces.Where(p => pieces.Exists(q => q.Size * 0.85 > p.Size && (Follows(q, p) ?? Leads(q, p)) != null)).OrderBy(p => p.Left).ToList();
        foreach (var mark in small)
        {
            var host = pieces.Where(q => q != mark && q.Size * 0.85 > mark.Size && Follows(q, mark) != null).MinBy(q => Math.Abs(mark.Left - q.Right));
            if (host == null)
            {
                // The mark of a note stands before it.
                if (pieces.Where(q => q != mark && q.Size * 0.85 > mark.Size && Leads(q, mark) != null).MinBy(q => q.Left) is { } note)
                {
                    note.Text = $"{Leads(note, mark)}{{{mark.Text}}} {note.Text}";
                    note.Left = mark.Left;
                    pieces.Remove(mark);
                }
                continue;
            }
            host.Text += $"{Follows(host, mark)}{{{mark.Text}}}";
            host.Right = Math.Max(host.Right, mark.Right);
            pieces.Remove(mark);
            var next = pieces.Where(q => q != host && Math.Abs(q.Baseline - host.Baseline) <= 0.05 * host.Size && q.Left >= host.Right - 0.1 * host.Size && q.Left - host.Right <= Widest(host.Size, host.IsTyped)).MinBy(q => q.Left);
            if (next == null)
                continue;
            host.Text += " " + next.Text;
            host.Right = next.Right;
            pieces.Remove(next);
        }
        return pieces;

        static string? Follows(TextPiece host, TextPiece mark) => Mark(host, mark, mark.Left - host.Right, 0.25);
        static string? Leads(TextPiece host, TextPiece mark) => Mark(host, mark, host.Left - mark.Right, 0.45);

        static string? Mark(TextPiece host, TextPiece mark, double gap, double most)
        {
            var rise = host.Baseline - mark.Baseline;
            return gap < -0.2 * host.Size || gap > most * host.Size ? null : rise > 0.1 * host.Size && rise < 0.75 * host.Size ? "^" : rise < -0.05 * host.Size && rise > -0.45 * host.Size ? "_" : null;
        }
    }
}
