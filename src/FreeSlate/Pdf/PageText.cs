using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A place on a page as it is shown, in points from its upper left corner.</summary>
public readonly record struct PdfPoint(double X,double Y);

/// <summary>An area with four straight sides on a page as it is shown, in points. The one of a piece of text is turned
/// like the text: its upper side runs above the letters from the first to the last one.</summary>
public readonly record struct PdfQuad(PdfPoint TopLeft,PdfPoint TopRight,PdfPoint BottomLeft,PdfPoint BottomRight)
{
    public static implicit operator PdfQuad(PdfViewBox box) => Of(box);

    /// <summary>The area of an upright box.</summary>
    public static PdfQuad Of(PdfViewBox box) => new(new(box.Left,box.Top),new(box.Left+box.Width,box.Top),
        new(box.Left,box.Top+box.Height),new(box.Left+box.Width,box.Top+box.Height));

    /// <summary>The area at another place.</summary>
    /// <param name="right">How far to the right, in points.</param>
    /// <param name="down">How far down.</param>
    public PdfQuad Moved(double right,double down) => Mapped(p => new(p.X+right,p.Y+down));

    /// <summary>The area turned clockwise around its middle.</summary>
    public PdfQuad Turned(double degrees)
    {
        var (sin,cos) = Math.SinCos(degrees*Math.PI/180);
        var (x,y) = Middle;
        return Mapped(p => new(x+(p.X-x)*cos-(p.Y-y)*sin,y+(p.X-x)*sin+(p.Y-y)*cos));
    }

    /// <summary>The area larger or smaller, around its middle.</summary>
    public PdfQuad Scaled(double factor)
    {
        var (x,y) = Middle;
        return Mapped(p => new(x+(p.X-x)*factor,y+(p.Y-y)*factor));
    }

    /// <summary>The same area for something that is to be seen in a mirror: its right side is on the left.</summary>
    public PdfQuad Mirrored() => new(TopRight,TopLeft,BottomRight,BottomLeft);

    /// <summary>The same area for something that is to be seen upside down in a mirror.</summary>
    public PdfQuad Flipped() => new(BottomLeft,BottomRight,TopLeft,TopRight);

    (double X,double Y) Middle => ((TopLeft.X+TopRight.X+BottomLeft.X+BottomRight.X)/4,(TopLeft.Y+TopRight.Y+BottomLeft.Y+BottomRight.Y)/4);

    PdfQuad Mapped(Func<PdfPoint,PdfPoint> place) => new(place(TopLeft),place(TopRight),place(BottomLeft),place(BottomRight));

    /// <summary>Whether a place lies in the area.</summary>
    public bool Contains(PdfPoint place)
    {
        PdfPoint[] corners = [TopLeft,TopRight,BottomRight,BottomLeft];
        bool left = false, right = false;
        for (int i = 0; i < 4; i++)
        {
            var (a,b) = (corners[i],corners[(i+1)%4]);
            double side = (b.X-a.X)*(place.Y-a.Y)-(b.Y-a.Y)*(place.X-a.X);
            left |= side < 0;
            right |= side > 0;
        }
        return !(left && right);
    }

    /// <summary>The upright box around the area.</summary>
    public PdfViewBox Bounds
    {
        get
        {
            double left = Math.Min(Math.Min(TopLeft.X,TopRight.X),Math.Min(BottomLeft.X,BottomRight.X));
            double top = Math.Min(Math.Min(TopLeft.Y,TopRight.Y),Math.Min(BottomLeft.Y,BottomRight.Y));
            return new(left,top,Math.Max(Math.Max(TopLeft.X,TopRight.X),Math.Max(BottomLeft.X,BottomRight.X))-left,
                Math.Max(Math.Max(TopLeft.Y,TopRight.Y),Math.Max(BottomLeft.Y,BottomRight.Y))-top);
        }
    }
}

/// <summary>Some of the characters of a page, as UTF-16 offsets into its text.</summary>
public readonly record struct PdfTextRange(int Start,int Length)
{
    public int End => Start+Length;
}

/// <summary>The text of a page and where its characters stand, for selecting some of it with a pointer. Places are given
/// in points on the page as it is shown. The text stands in the order in which the page draws it, like
/// <see cref="PdfDocument.Text(int)"/>. It stays valid when the document is changed or closed.</summary>
public sealed class PdfPageText
{
    // Letters one after the other on a common line, without a large gap. The direction is the one in which their
    // advance goes. The numbers are distances along it and across it, upwards.
    sealed class Run
    {
        internal int First, Last;
        internal double X, Y, From, To, Level, Above, Below, Size;
        internal int Start = int.MaxValue, End;
        internal bool Backwards;

        internal double Along(double x,double y) => x*X+y*Y;
        internal double Across(double x,double y) => x*Y-y*X;
        internal PdfPoint At(double along,double across) => new(along*X+across*Y,along*Y-across*X);
        internal PdfQuad Area => new(At(From,Level+Above),At(To,Level+Above),At(From,Level+Below),At(To,Level+Below));
    }

    readonly string text;
    readonly bool readable;
    readonly TextRangeMap.Cell[] cells;
    readonly List<Run> runs = [];
    // The first run of each block of lines below each other.
    readonly List<int> blocks = [];

    internal PdfPageText(int page,string text,bool readable,TextRangeMap map) : this(page,text,map.Letters(),readable) { }

    internal PdfPageText(int page,string text,IEnumerable<TextRangeMap.Cell> letters,bool readable = true)
    {
        (Page,this.text,this.readable,cells) = (page,text,readable,letters.ToArray());
        for (int i = 0; i < cells.Length; i++)
        {
            var next = Of(i);
            if (runs.Count != 0 && Continues(runs[^1],next)) Extend(runs[^1],next);
            else
            {
                if (runs.Count == 0 || !Below(runs[^1],next)) blocks.Add(runs.Count);
                runs.Add(next);
            }
        }
        foreach (var run in runs) run.Backwards = Reversed(run);
    }

    public int Page { get; }

    /// <summary>The text of the page. A document can prohibit copying it, but its places can always be asked for.</summary>
    public string Text => readable ? text : throw new UnauthorizedAccessException("PDF permissions prohibit copying text.");

    /// <summary>The characters of a range.</summary>
    public string this[PdfTextRange range] => Text.Substring(range.Start,range.Length);

    Run Of(int i)
    {
        var c = cells[i];
        double along = c.At.X*c.X+c.At.Y*c.Y, across = c.At.X*c.Y-c.At.Y*c.X;
        return new()
        {
            First = i, Last = i, X = c.X, Y = c.Y, From = along+Math.Min(0,c.Advance), To = along+Math.Max(0,c.Advance),
            Level = across, Above = c.Above, Below = c.Below, Size = c.Size, Start = c.Start, End = c.End
        };
    }

    static bool Parallel(Run a,Run b) => a.X*b.X+a.Y*b.Y > .9998;

    static bool Continues(Run line,Run next) => Parallel(line,next) &&
        Math.Abs(line.Level-next.Level) <= .5*Math.Max(line.Size,next.Size) &&
        next.From-line.To < 1.5*Math.Max(line.Size,next.Size) && line.From-next.To < 1.5*Math.Max(line.Size,next.Size);

    static void Extend(Run line,Run next)
    {
        line.Last = next.Last;
        (line.From,line.To) = (Math.Min(line.From,next.From),Math.Max(line.To,next.To));
        (line.Above,line.Below) = (Math.Max(line.Above,next.Level-line.Level+next.Above),Math.Min(line.Below,next.Level-line.Level+next.Below));
        (line.Start,line.End,line.Size) = (Math.Min(line.Start,next.Start),Math.Max(line.End,next.End),Math.Max(line.Size,next.Size));
    }

    // Whether a line stands under the one before it in the same column.
    static bool Below(Run line,Run next) => Parallel(line,next) && line.Level-next.Level is var step && step > 0 &&
        step < 2.5*Math.Max(line.Size,next.Size) && next.From < line.To && next.To > line.From;

    // Letters that are read from right to left follow each other against the direction of their line.
    bool Reversed(Run run)
    {
        int forward = 0, back = 0;
        double before = double.NaN;
        for (int i = run.First; i <= run.Last; i++)
        {
            if (cells[i].Advance == 0) continue;
            double at = run.Along(cells[i].At.X,cells[i].At.Y);
            if (at > before) forward++;
            else if (at < before) back++;
            before = at;
        }
        return back > forward || back == forward && text.AsSpan(run.Start,run.End-run.Start).IndexOfAnyInRange('\u0590','\u08ff') >= 0;
    }

    static double Outside(double value,double from,double to) => Math.Max(0,Math.Max(from-value,value-to));

    Run? Nearest(PdfPoint place)
    {
        Run? nearest = null;
        double least = double.PositiveInfinity;
        for (int b = 0; b < blocks.Count; b++)
        {
            int end = b+1 < blocks.Count ? blocks[b+1] : runs.Count;
            var first = runs[blocks[b]];
            double along = first.Along(place.X,place.Y), across = first.Across(place.X,place.Y);
            double from = double.PositiveInfinity, to = double.NegativeInfinity, near = to;
            Run? line = null;
            double level = double.PositiveInfinity;
            for (int i = blocks[b]; i < end; i++)
            {
                var run = runs[i];
                (from,to) = (Math.Min(from,run.From),Math.Max(to,run.To));
                double distance = Outside(across,run.Level+run.Below,run.Level+run.Above);
                if (distance >= level) continue;
                (level,line) = (distance,run);
            }
            // Beside a short line the place still belongs to it as long as others of its column reach as far.
            near = Math.Sqrt(level*level+Math.Pow(Outside(along,from,to),2));
            if (near == 0) near = -1/(1+Outside(along,line!.From,line.To));
            if (near >= least) continue;
            (least,nearest) = (near,line);
        }
        return nearest;
    }

    /// <summary>Whether a character stands at a place, so that a pointer there would select text.</summary>
    public bool IsText(PdfPoint place) => runs.Any(r => Outside(r.Along(place.X,place.Y),r.From,r.To) == 0 &&
        Outside(r.Across(place.X,place.Y),r.Level+r.Below,r.Level+r.Above) == 0);

    // The letter of a run at a distance along it, and whether its second half is there.
    (TextRangeMap.Cell Cell,bool After) Letter(Run run,PdfPoint place)
    {
        double along = run.Along(place.X,place.Y), least = double.PositiveInfinity;
        int found = run.First;
        bool after = false;
        for (int i = run.First; i <= run.Last; i++)
        {
            var c = cells[i];
            double at = run.Along(c.At.X,c.At.Y), from = at+Math.Min(0,c.Advance), to = at+Math.Max(0,c.Advance);
            double distance = Outside(along,from,to);
            // An accent belongs to the letter it stands on.
            if (distance >= least || c.Advance == 0 && i != run.First) continue;
            (least,found,after) = (distance,i,along > (from+to)/2 != run.Backwards);
        }
        return (cells[found],after);
    }

    /// <summary>The place between two characters that is nearest to a point, as an offset into the text: where a
    /// selection begins or ends. Null on a page without text.</summary>
    public int? OffsetAt(PdfPoint place)
    {
        if (Nearest(place) is not { } run) return null;
        var (cell,after) = Letter(run,place);
        if (!after) return cell.Start;
        // Accents that follow the letter are read with it.
        int end = cell.End;
        while (end < text.Length && CharUnicodeInfo.GetUnicodeCategory(text,end) is UnicodeCategory.NonSpacingMark) end++;
        return end;
    }

    /// <summary>What is selected by drawing from one point to another.</summary>
    public PdfTextRange Between(PdfPoint from,PdfPoint to)
    {
        if (OffsetAt(from) is not int a || OffsetAt(to) is not int b) return default;
        return new(Math.Min(a,b),Math.Abs(a-b));
    }

    /// <summary>The word at a point, or the one nearest to it.</summary>
    public PdfTextRange WordAt(PdfPoint place) => Nearest(place) is { } run ? WordAt(Letter(run,place).Cell.Start) : default;

    /// <summary>The word a character belongs to. A space or a sign stands for itself.</summary>
    public PdfTextRange WordAt(int offset)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(offset,text.Length);
        if (text.Length == 0) return default;
        int start = Math.Min(offset,text.Length-1);
        if (start > 0 && char.IsLowSurrogate(text[start]) && char.IsHighSurrogate(text[start-1])) start--;
        int end = start+Size(start);
        if (TextFlow.Unspaced(text[start])) return new(start,end-start);
        if (char.IsWhiteSpace(text[start]))
        {
            if (text[start] is '\r' or '\n') return new(start,0);
            while (start > 0 && Blank(start-1)) start--;
            while (end < text.Length && Blank(end)) end++;
            return new(start,end-start);
        }
        if (!Part(start)) return new(start,end-start);
        while (start > 0)
        {
            int before = start-1;
            if (before > 0 && char.IsLowSurrogate(text[before])) before--;
            if (!Part(before) || TextFlow.Unspaced(text[before])) break;
            start = before;
        }
        while (end < text.Length && Part(end) && !TextFlow.Unspaced(text[end])) end += Size(end);
        return new(start,end-start);

        bool Blank(int i) => char.IsWhiteSpace(text[i]) && text[i] is not ('\r' or '\n');
        int Size(int i) => char.IsHighSurrogate(text[i]) && i+1 < text.Length ? 2 : 1;
        bool Part(int i) => CharUnicodeInfo.GetUnicodeCategory(text,i) switch
        {
            UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter or
            UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.NonSpacingMark or
            UnicodeCategory.SpacingCombiningMark or UnicodeCategory.DecimalDigitNumber or UnicodeCategory.LetterNumber or
            UnicodeCategory.ConnectorPunctuation => true,
            // An apostrophe inside of a word, and what separates the digits of a number.
            _ => i > 0 && i+1 < text.Length && (text[i] is '\'' or '\u2019' && char.IsLetter(text[i-1]) && char.IsLetter(text[i+1]) ||
                text[i] is '.' or ',' && char.IsDigit(text[i-1]) && char.IsDigit(text[i+1]) || text[i] == '\u00ad')
        };
    }

    /// <summary>The line at a point, or the one nearest to it. The columns of a page are lines of their own.</summary>
    public PdfTextRange LineAt(PdfPoint place) => Nearest(place) is { } run ? new(run.Start,run.End-run.Start) : default;

    /// <summary>The line a character belongs to.</summary>
    public PdfTextRange LineAt(int offset)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(offset,text.Length);
        var run = runs.LastOrDefault(r => r.Start <= offset);
        return run == null ? default : new(run.Start,run.End-run.Start);
    }

    /// <summary>The areas a range covers, one for each line, or more where there are large gaps in it. They are what
    /// a viewer paints behind selected text and what a mark on the text covers.</summary>
    public IReadOnlyList<PdfQuad> Areas(PdfTextRange range)
    {
        if (range.Start < 0 || range.Length < 0 || range.Length > text.Length-range.Start) throw new ArgumentOutOfRangeException(nameof(range));
        var result = new List<PdfQuad>();
        if (range.Length == 0) return result;
        Run? line = null;
        foreach (var run in runs)
        {
            if (run.End <= range.Start || run.Start >= range.End) continue;
            for (int i = run.First; i <= run.Last; i++)
            {
                if (cells[i].End <= range.Start || cells[i].Start >= range.End || cells[i].Start == cells[i].End) continue;
                var next = Of(i);
                if (line != null && Continues(line,next)) Extend(line,next);
                else
                {
                    Close();
                    line = next;
                }
            }
        }
        Close();
        return result;

        void Close()
        {
            if (line != null && line.To > line.From) result.Add(line.Area);
        }
    }

    /// <summary>Where a cursor between two characters stands: an area without a width, or null where the text has no
    /// letters, for example between two lines.</summary>
    public PdfQuad? CursorAt(int offset)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(offset,text.Length);
        foreach (bool after in new[] { false,true })
            foreach (var run in runs)
                for (int i = run.First; run.Start <= offset && run.End >= offset && i <= run.Last; i++)
                {
                    var c = cells[i];
                    if ((after ? c.End : c.Start) != offset || c.Start == c.End || c.Advance == 0) continue;
                    var letter = Of(i);
                    double at = after != run.Backwards ? letter.To : letter.From;
                    PdfPoint top = letter.At(at,letter.Level+letter.Above), bottom = letter.At(at,letter.Level+letter.Below);
                    return new(top,top,bottom,bottom);
                }
        return null;
    }
}

public sealed partial class PdfDocument
{
    /// <summary>The text of a page with the places of its characters, for selecting some of it.</summary>
    public PdfPageText PageText(int page)
    {
        var p = Page(page);
        var map = new TextRangeMap(p.Width,p.Height);
        var result = RenderPage(p,page,false,textAreas:map);
        return new(page,result.Text,AccessRights.CanCopy,map);
    }
}
