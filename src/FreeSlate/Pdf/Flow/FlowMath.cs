using System.Text;
using Inset = FreeSlate.Pdf.PageReading.Inset;
using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate.Pdf;

/// <summary>A part of a formula, as ISO 29500-1, 22.1 has them: letters on a line, a fraction (above, below), a root (degree, inside), brackets (inside), a sum
/// (below, above, what it is of), something with an index and a power (base, index, power), and something with a limit (base, below).</summary>
/// <param name="Text">The letters, the brackets or the sign of the sum.</param>
/// <param name="Upright">Whether the letters are no variables.</param>
sealed record FlowMath(FlowMathKind Kind,string Text,bool Upright,params List<FlowMath>[] Parts)
{
    /// <summary>Whether the letters of a fraction are as large as those beside it, and whether the limits of a sum stand above and below it.</summary>
    internal bool Large { get; init; }
}

enum FlowMathKind { Letters, Fraction, Root, Brackets, Sum, Scripts, Limit }

sealed partial class FlowFormulas
{
    // Everything of a formula as such parts, or nothing if only one of its letters and lines stands where nobody can say without doubt what it means.
    List<FlowMath>? Tree(Part part,List<(double X,double Y,double R,double T)> lines)
    {
        if (part.Letters.Count > 200 || part.Size <= 0) return null;
        // Something else that stands in it or right above or below one of its sums could be a part of it.
        if (places.Near(part.Box).Any(l => !part.Letters.Contains(l) && Holds(part.Box,inks[l]))) return null;
        foreach (var sum in part.Letters.Where(l => PageReading.Operator(Sign(l))))
            if (inks[sum] is var ink && places.Near((ink.X,ink.Y-part.Size,ink.R,ink.T+part.Size)).Any(l => !part.Letters.Contains(l) && inks[l].X < ink.R && inks[l].R > ink.X)) return null;
        int used = lines.RemoveAll(b => part.Roots.Exists(o => Math.Abs(b.Y-o.Box.Y) < 1 && b.X > o.Box.X-1 && b.R < o.Box.R+1));
        if (used > part.Roots.Count) return null;
        int fractions = 0;
        var made = Parsed([.. part.Letters],lines,part.Roots,part.Size,part.Level,0);
        // A line that is left stands for a mean, or strikes something out.
        return made is { Count:>0 } && fractions == lines.Count && Whole(made) ? made : null;

        // A sum of nothing and an index without a letter would be empty boxes in Word.
        static bool Whole(List<FlowMath> parts) => parts.TrueForAll(p => p.Kind switch
        {
            FlowMathKind.Scripts or FlowMathKind.Limit or FlowMathKind.Fraction or FlowMathKind.Brackets => p.Parts[0].Count != 0,
            FlowMathKind.Root => p.Parts[1].Count != 0, FlowMathKind.Sum => p.Parts[2].Count != 0, _ => true,
        } && Array.TrueForAll(p.Parts,Whole));

        List<FlowMath>? Apart(Letter[] letters,List<(double X,double Y,double R,double T)> own,List<Root> roots,int depth)
        {
            if (letters.Length == 0) return [];
            double most = letters.Max(l => PageReading.Large(l) ? 0 : l.Size);
            if (most == 0) return null;
            return Parsed(letters,own,roots,most,letters.Where(l => l.Size > .85*most && !PageReading.Large(l)).GroupBy(l => Math.Round(l.Y*4)).MaxBy(g => g.Count())!.First().Y,depth);
        }

        List<FlowMath>? Parsed(Letter[] letters,List<(double X,double Y,double R,double T)> own,List<Root> roots,double most,double on,int depth)
        {
            if (letters.Length == 0) return own.Count == 0 && roots.Count == 0 ? [] : null;
            if (depth > 20) return null;
            double Middle(Letter l) => (inks[l].X+inks[l].R)/2;
            (double X,double Y,double R,double T)? bar = own.Count == 0 ? null : own.MaxBy(b => b.R-b.X);
            // The same order as in the description: brackets, roots, fractions, sums.
            var tall = letters.Where(l => PageReading.Bracket(l) && Side(Sign(l)) != 0).GroupBy(l => (Math.Round(l.X/most*4),Side(Sign(l)),Piece(Sign(l)) ? 0 : l.Start))
                .Select(g => (Side:g.Key.Item2,Letters:g.ToHashSet(),Box:g.Select(l => inks[l]).Aggregate(ContentTrace.Union))).Where(b => b.Box.T-b.Box.Y > 1.6*most && !(bar is { } wide && b.Box.X > wide.X-1 && b.Box.R < wide.R+1)).OrderBy(b => b.Box.X).ToList();
            if (tall.Count != 0)
            {
                if (tall[0].Side > 0) return null;
                int depths = 0, end = 0;
                do depths -= tall[end].Side;
                while (depths > 0 && ++end < tall.Count);
                if (end >= tall.Count) return null;
                double from = tall[0].Box.X, to = tall[end].Box.R;
                return Joined(Parsed([.. letters.Where(l => Middle(l) < from)],own.FindAll(b => b.R < from+1),roots.FindAll(o => o.Box.R < from+1),most,on,depth+1),
                    Parsed([.. letters.Where(l => Middle(l) >= from && Middle(l) <= to && !tall[0].Letters.Contains(l) && !tall[end].Letters.Contains(l))],own.FindAll(b => b.X > from-1 && b.R < to+1),roots.FindAll(o => o.Box.X > from-1 && o.Box.R < to+1),most,on,depth+1)
                        is { Count:>0 } inner ? [new(FlowMathKind.Brackets,Shape(tall[0].Letters)+Shape(tall[end].Letters),false,inner)] : null,
                    Parsed([.. letters.Where(l => Middle(l) > to)],own.FindAll(b => b.X > to-1),roots.FindAll(o => o.Box.X > to-1),most,on,depth+1));
            }
            if (roots.OrderByDescending(o => o.Box.R-o.Box.X).Cast<Root?>().FirstOrDefault() is { Box: var area } root && (bar is not { } longer || longer.Y > area.Y+1 && longer.T < area.T+1 && longer.X > area.X-1 && longer.R < area.R+1))
            {
                var rest = roots.FindAll(o => o != root);
                Letter[] inside = [.. letters.Where(l => l != root.Sign && Holds(Wider(area,.3),inks[l])).OrderBy(l => inks[l].X)], others = [.. letters.Except(inside).Where(l => l != root.Sign)];
                if (inside.Length == 0) return null;
                Letter[] degree = [.. inside.TakeWhile(l => l.Size < .8*inside.Max(o => PageReading.Large(o) ? 0 : o.Size))];
                if (Apart(degree,[],[],depth+1) is not { } first || Parsed(inside[degree.Length..],own.FindAll(b => b.X > area.X-1 && b.R < area.R+1),rest.FindAll(o => o.Box.X > area.X-1 && o.Box.R < area.R+1),most,on,depth+1) is not { Count:>0 } within) return null;
                return Joined(Parsed([.. others.Where(l => inks[l].X < area.X+1)],own.FindAll(b => b.R < area.X+1),rest.FindAll(o => o.Box.R < area.X+1),most,on,depth+1),[new(FlowMathKind.Root,"",false,first,within)],
                    Parsed([.. others.Where(l => inks[l].X >= area.X+1)],own.FindAll(b => b.X > area.R-1),rest.FindAll(o => o.Box.X > area.R-1),most,on,depth+1));
            }
            if (bar is var (x,y,r,_))
            {
                fractions++;
                var rest = own.FindAll(b => b != bar);
                Letter[] Chosen(Func<(double X,double Y),bool> chosen) => [.. letters.Where(l => inks[l] is var i && chosen(((i.X+i.R)/2,(i.Y+i.T)/2)))];
                bool Beside((double X,double Y,double R,double T) box,bool above) => box.X >= x-1 && box.R <= r+1 && (box.Y+box.T)/2 < y == above;
                bool large = letters.Any(l => l.Size > .85*most && !PageReading.Large(l) && Beside(inks[l],true));
                if (Apart(Chosen(p => p.X >= x-1 && p.X <= r+1 && p.Y < y),rest.FindAll(b => Beside(b,true)),roots.FindAll(o => Beside(o.Box,true)),depth+1) is not { Count:>0 } upper ||
                    Apart(Chosen(p => p.X >= x-1 && p.X <= r+1 && p.Y >= y),rest.FindAll(b => Beside(b,false)),roots.FindAll(o => Beside(o.Box,false)),depth+1) is not { Count:>0 } lower) return null;
                return Joined(Parsed(Chosen(p => p.X < x-1),rest.FindAll(b => b.R < x+1),roots.FindAll(o => o.Box.R < x+1),most,on,depth+1),[new(FlowMathKind.Fraction,"",false,upper,lower) { Large = large }],
                    Parsed(Chosen(p => p.X > r+1),rest.FindAll(b => b.X > r-1),roots.FindAll(o => o.Box.X > r-1),most,on,depth+1));
            }
            if (letters.Where(l => PageReading.Operator(Sign(l))).MinBy(l => inks[l].X) is { } sum)
            {
                var ink = inks[sum];
                double high = ink.T-ink.Y;
                double middle = (ink.X+ink.R)/2, end = ink.R;
                // Above it and below it, or beside it, one after the other.
                bool centered = letters.Any(l => l != sum && l.Size < .85*most && inks[l] is var i && i.X <= middle && i.R > ink.X-1.2*high && (i.T < ink.Y+.1*high || i.Y > ink.T-.1*high));
                Letter[] over = [], under = [];
                if (centered)
                {
                    Letter[] Near(bool above) => [.. letters.Where(l => l != sum && inks[l] is var i && (above ? i.T < ink.Y+.1*high : i.Y > ink.T-.1*high) && i.R > ink.X-1.2*high && i.X < ink.R+1.2*high)];
                    (over,under) = (Near(true),Near(false));
                }
                else
                {
                    var beside = new List<Letter>();
                    foreach (var letter in letters.Where(l => l != sum && inks[l].X > middle).OrderBy(l => inks[l].X))
                    {
                        if (letter.Size >= .85*most || inks[letter].X-end > .35*most) break;
                        beside.Add(letter);
                        end = Math.Max(end,inks[letter].R);
                    }
                    (over,under) = ([.. beside.Where(l => inks[l].Y+inks[l].T < ink.Y+ink.T)],[.. beside.Where(l => inks[l].Y+inks[l].T >= ink.Y+ink.T)]);
                }
                Letter[] left = [.. letters.Except(over).Except(under).Where(l => l != sum && inks[l].X < ink.X)], right = [.. letters.Except(over).Except(under).Except(left).Where(l => l != sum)];
                if (Apart(under,[],[],depth+1) is not { } low || Apart(over,[],[],depth+1) is not { } top) return null;
                return Joined(Parsed(left,[],[],most,on,depth+1),[new(FlowMathKind.Sum,Sign(sum).ToString(),false,low,top,[]) { Large = centered }],Parsed(right,[],[],most,on,depth+1));
            }
            return Line(letters,most,on,depth);
        }

        // Letters beside each other with their powers and indexes.
        List<FlowMath>? Line(Letter[] letters,double most,double on,int depth)
        {
            var result = new List<FlowMath>();
            Letter[] row = [.. letters.OrderBy(l => inks[l].X)];
            // What stands below a word, as with a limit.
            var lower = row.Where(l => l.Size < .85*most && row.Any(o => o.Size > .85*most && !PageReading.Large(o) && inks[o].T < inks[l].Y+.1*most && inks[l] is var i && (i.X+i.R)/2 > inks[o].X-.2*most && (i.X+i.R)/2 < inks[o].R+.2*most)).ToHashSet();
            if (lower.Count != 0)
            {
                double from = lower.Min(l => inks[l].X), to = lower.Max(l => inks[l].R);
                Letter[] main = [.. row.Where(l => !lower.Contains(l))], over = [.. main.Where(l => (inks[l].X+inks[l].R)/2 is var at && at > from-.2*most && at < to+.2*most)];
                int at = Array.IndexOf(main,over[0]);
                while (at > 0 && Variable(main[at-1]) && inks[main[at]].X-inks[main[at-1]].R < .15*most) at--;
                int end = Array.IndexOf(main,over[^1])+1;
                while (end < main.Length && Variable(main[end]) && inks[main[end]].X-inks[main[end-1]].R < .15*most) end++;
                if (Line(main[at..end],most,on,depth+1) is not { Count:1 } word || Apart([.. lower],[],[],depth+1) is not { Count:>0 } limit) return null;
                return Joined(Line(main[..at],most,on,depth+1),[new(FlowMathKind.Limit,"",false,word,limit)],Line(main[end..],most,on,depth+1));
            }
            double behind = double.MaxValue;
            for (int i = 0; i < row.Length; i++)
            {
                var letter = row[i];
                int way = Way(letter);
                double gap = inks[letter].X-behind;
                behind = Math.Max(inks[letter].R,behind == double.MaxValue ? 0 : behind);
                if (way == 0)
                {
                    if (Math.Abs(letter.Y-on) > .1*most && !PageReading.Large(letter) || Said(letter) is not { } sign) return null;
                    bool upright = Variable(letter) && !Slanted(letter), variable = Variable(letter);
                    // Word keeps the distances around signs by itself.
                    bool apart = gap > .2*most && (variable || char.IsDigit(sign[0])) && i > 0 && (Variable(row[i-1]) || char.IsDigit(row[i-1].Text,0) || Way(row[i-1]) != 0);
                    if (result is [..,{ Kind:FlowMathKind.Letters } last] && (!variable || last.Upright == upright || !last.Text.Any(char.IsLetter))) result[^1] = last with { Text = last.Text+(apart ? " " : "")+sign, Upright = variable ? upright : last.Upright };
                    else result.Add(new(FlowMathKind.Letters,(apart ? " " : "")+sign,upright));
                    continue;
                }
                int first = i;
                while (i+1 < row.Length && Way(row[i+1]) != 0) behind = Math.Max(behind,inks[row[++i]].R);
                var small = row[first..(i+1)];
                if (Apart([.. small.Where(l => Way(l) < 0)],[],[],depth+1) is not { } index || Apart([.. small.Where(l => Way(l) > 0)],[],[],depth+1) is not { } power) return null;
                result.Add(new(FlowMathKind.Scripts,"",false,[],index,power));
            }
            return Joined(result);

            int Way(Letter letter) => letter.Size > .85*most || PageReading.Large(letter) && Math.Abs(letter.Y-on) < .1*most ? 0 : letter.Y < on-.12*most ? 1 : letter.Y > on+.04*most ? -1 : 0;
        }
    }

    static readonly System.Buffers.SearchValues<char> closing = System.Buffers.SearchValues.Create("=<>+\u2212\u00b1\u2213,;\u2190\u2192\u21d2\u21d4\u2208\u2248\u2260\u2261\u2264\u2265\u223c\u221d");

    // A power belongs to the letter, the number or the bracket before it.
    static List<FlowMath>? Joined(params ReadOnlySpan<List<FlowMath>?> parts)
    {
        var result = new List<FlowMath>();
        foreach (var part in parts)
        {
            if (part == null) return null;
            foreach (var following in part)
            {
                var next = following;
                // What a sum is of goes as far as the next sum, difference or relation.
                if (result is [..,{ Kind:FlowMathKind.Sum, Parts:[var low,var top,var of] } sum])
                {
                    int at = next.Kind == FlowMathKind.Letters ? next.Text.AsSpan(of.Count == 0 ? 1 : 0).IndexOfAny(closing) is >= 0 and var found ? found+(of.Count == 0 ? 1 : 0) : next.Text.Length : 1;
                    if (at > 0)
                    {
                        if (Joined(of,[next.Kind == FlowMathKind.Letters ? next with { Text = next.Text[..at] } : next]) is not { } whole) return null;
                        result[^1] = sum with { Parts = [low,top,whole] };
                        if (next.Kind != FlowMathKind.Letters || at == next.Text.Length) continue;
                        next = next with { Text = next.Text[at..] };
                    }
                }
                if (next is not { Kind:FlowMathKind.Scripts, Parts:[{ Count:0 },..] } || result.Count == 0)
                {
                    result.Add(next);
                    continue;
                }
                var own = result[^1];
                result.RemoveAt(result.Count-1);
                if (own is { Kind:FlowMathKind.Letters, Text: var text })
                {
                    // One in front of a letter would have to be something else.
                    if (!char.IsLetterOrDigit(text[^1]) && !char.IsLowSurrogate(text[^1]) && text[^1] is not (')' or ']' or '}' or '|' or '\u2032' or '\u221e' or '\u2207')) return null;
                    int at = text.Length-(text.Length > 1 && char.IsLowSurrogate(text[^1]) ? 2 : 1);
                    if (char.IsDigit(text[^1])) while (at > 0 && (char.IsDigit(text[at-1]) || text[at-1] == '.' && at > 1 && char.IsDigit(text[at-2]))) at--;
                    else if (text[^1] is ')' or ']' && text.LastIndexOf(text[^1] == ')' ? '(' : '[') is >= 0 and var open) at = open;
                    if (at > 0) result.Add(own with { Text = text[..at] });
                    own = own with { Text = text[at..] };
                }
                result.Add(next with { Parts = [[own],.. next.Parts[1..]] });
            }
        }
        return result;
    }

    static bool Variable(Letter letter) => letter.Text is ['\ud835',_] or "\u210e" || letter.Text.Length == 1 && char.IsLetter(Sign(letter));

    static bool Slanted(Letter letter) => letter.Style.Italic || letter.Text is ['\ud835',_] or "\u210e";

    // The letter itself. Word makes those of variables slanted that Unicode has as letters of their own.
    static string? Said(Letter letter)
    {
        if (letter.Text == "\u210e") return "h";
        if (letter.Text is ['\ud835',_])
        {
            int code = char.ConvertToUtf32(letter.Text,0);
            return code switch
            {
                >= 0x1d434 and < 0x1d44e => ((char)('A'+code-0x1d434)).ToString(), >= 0x1d44e and < 0x1d468 => ((char)('a'+code-0x1d44e)).ToString(),
                >= 0x1d6e2 and < 0x1d6fb => ((char)('\u0391'+code-0x1d6e2)).ToString(), >= 0x1d6fc and < 0x1d715 => ((char)('\u03b1'+code-0x1d6fc)).ToString(), 0x1d6fb => "\u2207", 0x1d715 => "\u2202", _ => letter.Text,
            };
        }
        char sign = Sign(letter);
        return sign switch { '\0' => null, '-' => "\u2212", >= '\ue000' and < '\uf900' => null, _ => char.IsControl(sign) || char.IsSurrogate(sign) ? null : sign.ToString() };
    }
}
