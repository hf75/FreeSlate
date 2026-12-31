using System.Text;
using FreeSlate.Text;

namespace FreeSlate.Ocr;

/// <summary>A word that has been read.</summary>
/// <param name="From">Where it begins and ends along its line, in pixels of the picture.</param>
/// <param name="Sure">How sure the network is, from 0 to 1.</param>
readonly record struct ReadWord(string Text,double From,double To,double Sure);

/// <summary>A line that has been read.</summary>
/// <param name="Above">Where the letters begin below the upper edge of the strip, and where they end.</param>
/// <param name="Halves">How much ink each row of the strip has in the first and in the second half of the line, and where along the line
/// its middle is.</param>
sealed record ReadLine(Strip Strip,IReadOnlyList<ReadWord> Words,double Above,double Below,double Sure,(double Middle,int[] Rows)[] Halves)
{
    internal string Text => string.Join(' ',Words.Select(w => w.Text));

    /// <summary>The line that the letters stand on: how far it is below the upper edge of the strip at its beginning, and how much farther
    /// with each pixel along it. This is where most of the ink ends.</summary>
    /// <param name="near">Where it should be.</param>
    /// <param name="size">The size of the letters.</param>
    internal (double Below,double Slope) Stand(double near,double size)
    {
        if (Halves is not [var first,var second] || Ends([.. first.Rows.Zip(second.Rows,(a,b) => a+b)],near,.15*size) is not { } whole) return (near,0);
        if (second.Middle-first.Middle < 2*size || Ends(first.Rows,whole,.08*size) is not { } left || Ends(second.Rows,whole,.08*size) is not { } right) return (whole,0);
        double slope = (right-left)/(second.Middle-first.Middle);
        return (left-slope*first.Middle,slope);
    }

    double? Ends(int[] rows,double near,double reach)
    {
        double row = Strip.High/rows.Length, most = .1*rows.Max();
        int best = 0;
        for (int y = Math.Max(3,(int)Math.Ceiling((near-reach)/row)); y <= Math.Min(rows.Length-3,(near+reach)/row); y++)
            if (Less(y)+(Less(y-1)+Less(y+1))/2.0 is var less && less > most) (most,best) = (less,y);
        if (best == 0) return null;
        var around = Enumerable.Range(best-2,5).Select(y => (Row:y,Less:(double)Math.Max(0,Less(y)))).ToArray();
        return row*around.Sum(a => a.Row*a.Less)/around.Sum(a => a.Less);

        int Less(int y) => rows[y-1]-rows[y];
    }
}

/// <summary>Reads lines of text. The network goes along a line and says for each small step which letter is there, or that there is none
/// or still the same one.</summary>
sealed class LineReader(Network network,Alphabet letters)
{
    // How high the network sees a line, and how long it is at least.
    const int High = 48, Shortest = 320, Longest = 3200;

    /// <param name="weights">How probable each letter is in the language of the text.</param>
    internal ReadLine Read(Picture picture,Strip strip,float[] weights,CancellationToken token)
    {
        int wide = Math.Clamp((int)Math.Ceiling(High*strip.Long/strip.High),4,Longest), width = Math.Max(wide,Shortest);
        var pixels = picture.Cut(strip,wide,High);
        var seen = Tensor.Rent(1,3,High,width);
        // What is behind the end is neither black nor white.
        seen.Span.Clear();
        for (int layer = 0; layer < 3; layer++)
            for (int y = 0; y < High; y++)
                for (int x = 0, from = y*wide*3+layer, to = (layer*High+y)*width; x < wide; x++, from += 3) seen.Values[to++] = pixels[from]/127.5f-1;
        var said = network.Run(seen,false,token);
        seen.Return();
        if (said.Shape is not [1,int steps,int kinds] || kinds < letters.Count+1 || kinds > weights.Length) throw new InvalidDataException("The network for reading does not fit to its letters.");
        var found = new List<Letter>();
        double step = width/(double)steps;
        for (int i = 0, last = 0; i < steps; i++)
        {
            var row = said.Values.AsSpan(i*kinds,kinds);
            int best = 0;
            for (int k = 1; k < kinds; k++)
                if (row[k] > row[best]) best = k;
            // Which letter it is, if there is one.
            if (best != 0 && weights[best] < 1)
                for (int k = 1; k < kinds; k++)
                    if (row[k]*weights[k] > row[best]*weights[best]) best = k;
            if (best != 0 && (i+.5)*step < wide+step)
            {
                double at = Math.Min(wide,(i+.5)*step), digit = letters.Digit(best) is > 0 and var like ? row[like]/row[best] : 0;
                // Several steps can say the same letter.
                if (best == last) found[^1] = found[^1] with { At = at,Sure = Math.Max(found[^1].Sure,row[best]),Digit = Math.Max(found[^1].Digit,digit) };
                else found.Add(new(letters[best],at,row[best],digit));
            }
            last = best;
        }
        said.Return();
        var ink = new Ink(pixels,wide,High);
        var words = Words(found,ink,wide);
        double scale = strip.Long/wide, sure = found.Count == 0 ? 0 : found.Where(f => f.Text != " ").Select(f => f.Sure).DefaultIfEmpty(0).Average();
        var (above,below) = ink.Rows(words.Select(w => (w.From,w.To)));
        return new(strip,[.. Ordered(words).Select(w => w with { From = w.From*scale,To = w.To*scale })],above*strip.High/High,below*strip.High/High,sure,
            [.. ink.Halves(words.Select(w => (w.From,w.To))).Select(h => (h.Middle*scale,h.Rows))]);
    }

    // The network goes from left to right. This is the order in which people read, also for Arabic and its numbers.
    static IEnumerable<ReadWord> Ordered(List<ReadWord> words)
    {
        string seen = string.Join(' ',words.Select(w => w.Text));
        if (!Bidi.HasRightToLeft(seen)) return words;
        int right = seen.Count(c => Bidi.Classify(c) is Bidi.Type.R or Bidi.Type.AL), left = seen.Count(c => Bidi.Classify(c) == Bidi.Type.L);
        var levels = Bidi.Levels(seen,right >= left);
        // Which word each letter belongs to.
        var owners = new int[seen.Length];
        for (int i = 0, word = 0; i < seen.Length; i++) owners[i] = seen[i] == ' ' ? -1-word++ : word;
        var said = new List<int>();
        var texts = words.Select(_ => new StringBuilder()).ToArray();
        foreach (int i in Bidi.Reorder(levels))
        {
            if (owners[i] is var word && word < 0) continue;
            if (texts[word].Length == 0) said.Add(word);
            texts[word].Append(levels[i]%2 != 0 ? Mirrored(seen[i]) : seen[i]);
        }
        return said.Select(w => words[w] with { Text = texts[w].ToString() });

        // What opens for somebody who reads from the right looks like what closes for others.
        static char Mirrored(char c) => "()[]{}<>«»".IndexOf(c) is var at and >= 0 ? "()[]{}<>«»"[at^1] : c;
    }

    /// <param name="Digit">How probable it is that this letter is the digit that looks like it, in relation to the letter itself.</param>
    readonly record struct Letter(string Text,double At,double Sure,double Digit);

    // Typewriters have no 1, and many an O looks like a 0. What stands in a number is a digit if the network can imagine that.
    static string Said(Letter[] word)
    {
        string text = string.Concat(word.Select(w => w.Text));
        if (text.Length != word.Length || !text.Any(char.IsDigit) || text.Any(c => char.IsLetter(c) && c is not ('l' or 'I' or 'O' or 'o'))) return Alphabet.Plain(text);
        var result = text.ToCharArray();
        for (int i = 0; i < result.Length; i++)
        {
            // Behind a number it can be a unit, and before a point it can hardly be anything else.
            double least = i > 0 && char.IsDigit(text[i-1]) && !text[(i+1)..].Any(char.IsLetterOrDigit) ? .3 : i+2 < text.Length && text[i+1] is '.' or ',' && char.IsDigit(text[i+2]) ? .01 : .05;
            if (word[i].Digit >= least) result[i] = text[i] is 'l' or 'I' ? '1' : '0';
        }
        return new(result);
    }

    // Letters between spaces, and where the ink of each word begins and ends.
    static List<ReadWord> Words(List<Letter> letters,Ink ink,int wide)
    {
        var words = new List<ReadWord>();
        double last = 0;
        for (int i = 0; i < letters.Count; i++)
        {
            if (letters[i].Text == " ") continue;
            var word = letters.Skip(i).TakeWhile(l => l.Text != " ").ToArray();
            double from = words.Count == 0 ? ink.Begin(word[0].At) : 0;
            if (words.Count != 0)
            {
                (double end,from) = ink.Gap(last,word[0].At);
                words[^1] = words[^1] with { To = end };
            }
            last = word[^1].At;
            words.Add(new(Said(word),from,wide,word.Average(w => w.Sure)));
            i += word.Length;
        }
        if (words.Count != 0) words[^1] = words[^1] with { To = ink.End(last) };
        return words;
    }

    /// <summary>Where a picture of a line has ink: what differs from its paper.</summary>
    sealed class Ink
    {
        readonly int wide, high;
        readonly bool[] pixels;
        // How many pixels with ink each column has.
        readonly int[] columns;

        internal Ink(float[] colors,int wide,int high)
        {
            (this.wide,this.high) = (wide,high);
            var gray = new int[wide*high];
            var counts = new int[256];
            for (int i = 0; i < gray.Length; i++) counts[gray[i] = (int)Math.Clamp(.114*colors[3*i]+.587*colors[3*i+1]+.299*colors[3*i+2],0,255)]++;
            // The best limit between two kinds of pixels is the one that leaves the least difference within each of them.
            double all = 0, below = 0, best = -1;
            for (int i = 0; i < 256; i++) all += i*(double)counts[i];
            int limit = 127, less = 0;
            for (int i = 0; i < 255; i++)
            {
                less += counts[i];
                below += i*(double)counts[i];
                if (less == 0 || less == gray.Length) continue;
                double a = below/less, b = (all-below)/(gray.Length-less), between = (double)less*(gray.Length-less)*(a-b)*(a-b);
                if (between > best) (best,limit) = (between,i);
            }
            // Paper is what there is more of.
            bool dark = gray.Count(g => g <= limit) <= gray.Length/2;
            pixels = [.. gray.Select(g => g <= limit == dark)];
            columns = new int[wide];
            // The next lines can reach into the first and the last rows.
            for (int y = high/10; y < high-high/10; y++)
                for (int x = 0; x < wide; x++) if (pixels[y*wide+x]) columns[x]++;
        }

        bool Empty(int x) => columns[x] <= 1;

        // The widest part without ink between two places, or the middle if there is none.
        internal (double From,double To) Gap(double left,double right)
        {
            int first = Math.Clamp((int)left,0,wide-1), last = Math.Clamp((int)right,0,wide-1);
            var best = (From:0,To:0);
            for (int x = first; x <= last; x++)
            {
                if (!Empty(x)) continue;
                int from = x;
                while (x <= last && Empty(x)) x++;
                if (x-from > best.To-best.From) best = (from,x);
            }
            return best.To > best.From ? best : ((left+right)/2,(left+right)/2);
        }

        // The first ink of a line before the middle of its first letter.
        internal double Begin(double at)
        {
            int x = Math.Clamp((int)at,0,wide-1);
            for (int empty = 0, from = x; from >= 0 && empty < high/3; from--)
                if (Empty(from)) empty++;
                else (x,empty) = (from,0);
            return Math.Min(x,at);
        }

        internal double End(double at)
        {
            int x = Math.Clamp((int)at,0,wide-1);
            for (int empty = 0, from = x; from < wide && empty < high/3; from++)
                if (Empty(from)) empty++;
                else (x,empty) = (from,0);
            return Math.Max(x+1,at);
        }

        int[] Columns(IEnumerable<(double From,double To)> words) => [.. words.SelectMany(w => Enumerable.Range(Math.Max(0,(int)w.From),Math.Max(0,Math.Min(wide,(int)Math.Ceiling(w.To))-Math.Max(0,(int)w.From))))];

        // How much ink each row has.
        int[] Rows(int[] columns)
        {
            var rows = new int[high];
            foreach (int x in columns)
                for (int y = 0; y < high; y++) if (pixels[y*wide+x]) rows[y]++;
            // A line that has been drawn above or below the text does not belong to its letters.
            for (int y = 0; y < high; y++)
                if (rows[y] > .85*columns.Length) rows[y] = 0;
            return rows;
        }

        internal IEnumerable<(double Middle,int[] Rows)> Halves(IEnumerable<(double From,double To)> words)
        {
            var columns = Columns(words);
            foreach (var half in new[] { columns[..(columns.Length/2)],columns[(columns.Length/2)..] })
                if (half.Length != 0) yield return (half.Average(),Rows(half));
        }

        // The rows in which the words have ink, from the middle on: what belongs to other lines has a gap before it.
        internal (double Above,double Below) Rows(IEnumerable<(double From,double To)> words)
        {
            var columns = Columns(words);
            var rows = Rows(columns);
            int least = columns.Length/400, top = high/2, bottom = high/2;
            for (int y = high/2, empty = 0; y >= 0 && empty < 3; y--)
                if (rows[y] <= least) empty++;
                else (top,empty) = (y,0);
            for (int y = high/2, empty = 0; y < high && empty < 3; y++)
                if (rows[y] <= least) empty++;
                else (bottom,empty) = (y+1,0);
            return bottom-top < high/6 ? (high*.15,high*.85) : (top,bottom);
        }
    }
}
