using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate.Pdf;

/// <summary>Text that stands a second time at its own place, or directly beside it: a shadow, or letters that a program has made
/// bold that way. It is one text for whoever reads it, and what lies on top is the one that is seen.</summary>
static class LetterCopies
{
    // How far a copy can be away, compared with the size of the letters.
    const double Far = .15;
    const double Grid = 4;

    /// <summary>Take the copies out of a list. The letters above them know them as their twins.</summary>
    /// <returns>Which parts of the text the copies are, and how far away the text is that lies over them.</returns>
    internal static List<(int Start,int End,int By)> Merge(List<Letter> letters)
    {
        var result = new List<(int,int,int)>();
        // Some effects need a text three times.
        for (int i = 0; i < 4 && Merge(letters,result); i++) { }
        return result;
    }

    static bool Merge(List<Letter> letters,List<(int,int,int)> result)
    {
        int known = result.Count;
        var above = new bool[letters.Count];
        var places = new Dictionary<(string,long,long),List<int>>();
        var below = new int[letters.Count];
        for (int i = 0; i < letters.Count; i++)
        {
            var letter = letters[i];
            below[i] = -1;
            if (letter.Blank || !(letter.Size > 0) || !double.IsFinite(letter.X+letter.Y) || Math.Abs(letter.X)+Math.Abs(letter.Y) > 1e6) continue;
            double far = Math.Min(Far*letter.Size,10*Grid), least = far;
            for (long x = Cell(letter.X-far); x <= Cell(letter.X+far); x++)
                for (long y = Cell(letter.Y-far); y <= Cell(letter.Y+far); y++)
                    foreach (int k in places.GetValueOrDefault((letter.Text,x,y)) ?? [])
                        if (Alike(letters[k],letter) && double.Hypot(letters[k].X-letter.X,letters[k].Y-letter.Y) is var way && way <= least) (least,below[i]) = (way,k);
            var key = (letter.Text,Cell(letter.X),Cell(letter.Y));
            if (!places.TryGetValue(key,out var list)) places[key] = list = [];
            // Each letter only looks at a few others.
            if (list.Count < 50) list.Add(i);
        }
        for (int i = 0; i < letters.Count; i++)
        {
            int first = below[i];
            if (first < 0 || above[first]) continue;
            var (dx,dy,near) = (letters[i].X-letters[first].X,letters[i].Y-letters[first].Y,.03*letters[i].Size);
            int count = 0, seen = 0;
            for (; first+count < i && i+count < letters.Count; count++)
            {
                var (a,b) = (letters[first+count],letters[i+count]);
                if (above[first+count] || a.Text != b.Text || !Alike(a,b) || Math.Abs(b.X-a.X-dx) > near || Math.Abs(b.Y-a.Y-dy) > near) break;
                if (!b.Blank) seen++;
            }
            while (count > 0 && letters[i+count-1].Blank && seen > 0 && Follows(letters,first+count-1) && !Follows(letters,i+count-1)) count--;
            // Two single letters can be close to each other by chance, unless they are all that is written.
            if (seen < 2 && !(Alone(letters[first]) && Alone(letters[i]))) continue;
            for (int k = 0; k < count; k++)
            {
                var (a,b) = (letters[first+k],letters[i+k]);
                above[first+k] = true;
                (b.Twins ??= []).Add((a.Mark,a.Index));
                if (a.Twins != null) b.Twins.AddRange(a.Twins);
                if (a.End <= a.Start) continue;
                if (result.Count > known && result[^1] is var (start,end,by) && by == b.Start-a.Start && a.Start >= start && a.Start <= end+1) result[^1] = (start,Math.Max(end,a.End),by);
                else result.Add((a.Start,a.End,b.Start-a.Start));
            }
            i += count-1;
        }
        if (!above.Contains(true)) return false;
        int at = 0;
        letters.RemoveAll(_ => above[at++]);
        return true;

        static long Cell(double value) => (long)Math.Floor(value/Grid);
    }

    // Whether more of the same string comes behind a letter.
    static bool Follows(List<Letter> letters,int at) => at+1 < letters.Count && letters[at+1].Mark == letters[at].Mark;

    static bool Alone(Letter letter) => letter.Mark.Letters.Count(l => l.Ink != null) == 1;

    // Whether a clip path cuts a letter off. The end of a text that is too long for its cell can lie below the one in the next cell, without being a copy of it.
    static bool Cut(Letter letter)
    {
        if (letter.Mark.Look is not { Clip:var clip }) return false;
        double x = letter.X+letter.DirX*letter.Advance/2+.3*letter.Size*letter.DirY, y = letter.Y+letter.DirY*letter.Advance/2-.3*letter.Size*letter.DirX;
        return x < clip.X || x > clip.R || y < clip.Y || y > clip.T;
    }

    static bool Alike(Letter a,Letter b) => a.Mark != b.Mark && a.Blank == b.Blank && Math.Abs(a.Size-b.Size) <= .02*b.Size && a.DirX*b.DirX+a.DirY*b.DirY > .9998 &&
        (a.Style.Font == b.Style.Font || a.Style.Font != null && a.Style.Font.Name == b.Style.Font?.Name) && a.Mark.Look?.Blank == b.Mark.Look?.Blank && a.Mark.Hidden == b.Mark.Hidden && Cut(a) == Cut(b);
}
