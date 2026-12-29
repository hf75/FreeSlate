using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Collects what a document holds and its pages do not show, in the words in which a program can tell its user.</summary>
sealed class HiddenFindings
{
    readonly Dictionary<(PdfHiddenData Kind,int? Page,string Text,PdfQuad? Area),int> known = [];
    readonly Dictionary<(PdfHiddenData Kind,int Page,string Text),(double X,double Y,double R,double T)> places = [];
    readonly Dictionary<int,StringBuilder> recognized = [];
    readonly List<PdfHiddenItem> items = [];

    internal bool Any => items.Count+places.Count+recognized.Count != 0;

    /// <summary>What a kind consists of, in the order of the pages.</summary>
    internal IReadOnlyList<PdfHiddenItem> Items() => items
        .Concat(places.Select(p => new PdfHiddenItem(p.Key.Kind,p.Key.Page,p.Key.Text) { Area = Area(p.Value) }))
        .Concat(recognized.Select(r => new PdfHiddenItem(PdfHiddenData.RecognizedText,r.Key,r.Value.ToString().TrimEnd())))
        .Select((item,at) => (item,at)).OrderBy(i => i.item.Kind).ThenBy(i => i.item.Page ?? 0).ThenBy(i => i.at).Select(i => i.item).ToArray();

    static PdfQuad? Area((double X,double Y,double R,double T) box) => box.R < box.X || box.T < box.Y ? null : PdfQuad.Of(new(box.X,box.Y,box.R-box.X,box.T-box.Y));

    /// <summary>One thing. The same thing on the same page is told once.</summary>
    internal void Add(PdfHiddenData kind,int? page,string text,PdfQuad? area = null)
    {
        text = Shortened(text);
        if (known.TryAdd((kind,page,text,area),1)) items.Add(new(kind,page,text) { Area = area });
    }

    /// <summary>A part of a drawing. All of them on a page are one thing.</summary>
    internal void Reach(PdfHiddenData kind,int page,string text,(double X,double Y,double R,double T) box)
    {
        var key = (kind,page,Shortened(text));
        places[key] = places.TryGetValue(key,out var before) ? ContentTrace.Union(before,box) : box;
    }

    static string Shortened(string text)
    {
        const int most = 2000;
        text = text.Trim();
        if (text.Contains('\r')) text = text.Replace("\r\n","\n").Replace('\r','\n');
        if (text.Length <= most) return text;
        int end = most-1;
        return text[..(char.IsHighSurrogate(text[end-1]) ? end-1 : end)]+"…";
    }

    /// <summary>The beginning of a program.</summary>
    internal static string Beginning(string script)
    {
        const int most = 200;
        var text = string.Join(' ',script[..Math.Min(script.Length,20*most)].Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries));
        return text.Length <= most ? text : text[..(char.IsHighSurrogate(text[most-2]) ? most-2 : most-1)]+"…";
    }

    /// <summary>Letters nobody sees, in the order in which they are drawn. Those that follow each other on a line are one thing.</summary>
    internal void Letters(int page,IEnumerable<(ContentTrace.TextMark Text,PdfHiddenData[] Why)> strings)
    {
        foreach (var kind in strings.SelectMany(s => s.Why).Where(w => w != PdfHiddenData.None).Distinct().ToArray())
            foreach (var (text,area) in Lines(strings.SelectMany(s => s.Text.Letters.Where((_,i) => s.Why[i] == kind).Select(l => (l,s.Text.Font?.Vertical == true)))))
            {
                if (kind != PdfHiddenData.RecognizedText)
                {
                    Add(kind,page,text,area);
                    continue;
                }
                if (!recognized.TryGetValue(page,out var all)) recognized[page] = all = new();
                all.Append(text).Append('\n');
            }
    }

    static IEnumerable<(string Text,PdfQuad Area)> Lines(IEnumerable<(ContentTrace.Letter Letter,bool Vertical)> letters)
    {
        var text = new StringBuilder();
        Matrix frame = Matrix.Identity, back = Matrix.Identity;
        var box = ContentTrace.Nothing;
        (double X,double Y) pen = (0,0), ahead = (1,0);
        foreach (var (letter,vertical) in letters)
        {
            var m = letter.Place;
            double size = Math.Sqrt(m.C*m.C+m.D*m.D), wide = Math.Sqrt(m.A*m.A+m.B*m.B);
            if (!(size > 0 && wide > 0) || Math.Abs(m.A*m.D-m.B*m.C) < 1e-12) continue;
            var to = vertical ? (X:-m.C/size,Y:-m.D/size) : (X:m.A/wide,Y:m.B/wide);
            var at = m.Map((0,0));
            double along = (at.X-pen.X)*ahead.X+(at.Y-pen.Y)*ahead.Y, across = Math.Abs((at.X-pen.X)*ahead.Y-(at.Y-pen.Y)*ahead.X);
            if (text.Length != 0 && (to.X*ahead.X+to.Y*ahead.Y < .95 || across > .45*size || along < -.6*size || along > 8*size))
            {
                if (Line() is { } line) yield return line;
                text.Clear();
            }
            if (text.Length == 0)
            {
                (frame,back,box) = (m,m.Invert(),ContentTrace.Nothing);
                if (string.IsNullOrWhiteSpace(letter.Text)) continue;
            }
            else if (along > .2*size && !char.IsWhiteSpace(text[^1]) && !string.IsNullOrWhiteSpace(letter.Text)) text.Append(' ');
            text.Append(letter.Text);
            foreach (var corner in ContentTrace.Corners(vertical ? (0,-1,1,0) : (0,-.2,letter.Width,.8)))
            {
                var (x,y) = back.Map(m.Map(corner));
                box = ContentTrace.Around(box,x,y);
            }
            (pen,ahead) = (m.Map(vertical ? (0,-1) : (letter.Width,0)),to);
        }
        if (Line() is { } last) yield return last;

        (string,PdfQuad)? Line()
        {
            string said = text.ToString().Trim();
            if (said.Length == 0) return null;
            PdfPoint Corner(double x,double y) => frame.Map((x,y)) is var p ? new(p.Item1,p.Item2) : default;
            return (said,new(Corner(box.X,box.T),Corner(box.R,box.T),Corner(box.X,box.Y),Corner(box.R,box.Y)));
        }
    }
}
