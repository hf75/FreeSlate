using FreeSlate.Html;
using Letter = FreeSlate.Pdf.PageReading.Letter;
using Paragraph = FreeSlate.Pdf.PageReading.Paragraph;

namespace FreeSlate.Pdf;

/// <summary>What a page draws, and which of its operators do it.</summary>
sealed class PageItems
{
    /// <param name="Paragraph">For a text.</param>
    /// <param name="Mark">For everything else, with the program that draws it.</param>
    internal sealed record Entry(PdfPageItem Item,Paragraph? Paragraph,ContentTrace.Run? Run,ContentTrace.Mark? Mark);

    readonly PageReading reading;
    readonly PageSight sight;
    readonly PdfPage page;
    readonly int number;
    readonly PdfFile file;
    readonly Dictionary<ContentTrace.TextMark,PdfHiddenData[]> letters = new(ReferenceEqualityComparer.Instance);

    internal List<Entry> Entries { get; } = [];

    /// <param name="readable">Whether a picture can be read.</param>
    internal PageItems(PdfFile file,PdfPage page,int number,ContentTrace trace,PageReading reading,Func<Dict,bool> readable,CancellationToken token)
    {
        (this.file,this.page,this.number,this.reading) = (file,page,number,reading);
        sight = new(trace,page.Width,page.Height,Shown,readable,token);
        var texts = new Dictionary<ContentTrace.Mark,List<Paragraph>>(ReferenceEqualityComparer.Instance);
        foreach (var paragraph in reading.Paragraphs)
            if (paragraph.Lines.SelectMany(l => l.Letters).Where(l => !l.Blank && l.Mark.Look != null).MinBy(l => l.Mark.Look!.Order) is { } first)
            {
                if (!texts.TryGetValue(first.Mark,out var list)) texts[first.Mark] = list = [];
                list.Add(paragraph);
            }
        foreach (var (run,mark) in sight.Marks)
        {
            token.ThrowIfCancellationRequested();
            switch (mark)
            {
                case ContentTrace.TextMark:
                    foreach (var paragraph in texts.GetValueOrDefault(mark) ?? [])
                    {
                        var why = paragraph.Lines.SelectMany(l => l.Letters).Where(l => !l.Blank && l.Mark.Look != null).Select(Why).ToArray();
                        Add(Text(paragraph),why.Contains(PdfHiddenData.None) ? PdfHiddenData.None : why[0],paragraph,null,null);
                    }
                    break;
                case ContentTrace.ImageMark picture: Add(Picture(picture),sight.Picture(picture,PdfHiddenData.All).Why,null,run,mark); break;
                case ContentTrace.PathMark { Look.Blank:false } path: Add(Drawing(path),sight.Path(path,PageSight.Box(path)),null,run,mark); break;
                case ContentTrace.ShadingMark { Pattern:null,Look.Blank:false } shading:
                    Add(new PdfDrawingItem(PdfQuad.Of(Box(shading.Look!.Clip))) { Patterned = true,Visible = Visible(shading,shading.Look.Clip) },sight.Shading(shading),null,run,mark);
                    break;
            }
        }

        bool Shown(ContentTrace.Scope? scope)
        {
            for (; scope != null; scope = scope.Outer)
                if (trace.Shown?.Invoke(scope.Layer) == false) return false;
            return true;
        }

        void Add(PdfPageItem item,PdfHiddenData hidden,Paragraph? paragraph,ContentTrace.Run? run,ContentTrace.Mark? mark) =>
            Entries.Add(new(item with { Page = number,Index = Entries.Count,Hidden = hidden },paragraph,run,mark));
    }

    // Why nobody sees a letter where it stands.
    PdfHiddenData Why(Letter letter)
    {
        if (!letters.TryGetValue(letter.Mark,out var why)) letters[letter.Mark] = why = sight.Letters(letter.Mark);
        return why[letter.Index];
    }

    PdfViewBox Box((double X,double Y,double R,double T) box)
    {
        var (x,y,r,t) = ContentTrace.Common(box,(0,0,page.Width,page.Height));
        return new(x,y,Math.Max(0,r-x),Math.Max(0,t-y));
    }

    PdfViewBox Visible(ContentTrace.Mark mark,(double X,double Y,double R,double T) box) => Box(ContentTrace.Common(box,mark.Look?.Clip ?? box));

    static PdfQuad Quad(Matrix m,(double X,double Y,double R,double T) box)
    {
        return new(Corner(box.X,box.T),Corner(box.R,box.T),Corner(box.X,box.Y),Corner(box.R,box.Y));

        PdfPoint Corner(double x,double y) => m.Map((x,y)) is var (a,b) ? new(a,b) : default;
    }

    PdfPictureItem Picture(ContentTrace.ImageMark mark)
    {
        // Some pictures are nothing but a color, and their mask has the shape.
        var mask = file.Dictionary(mark.Image.Get("SMask")) ?? file.Dictionary(mark.Image.Get("Mask"));
        return new(Quad(mark.Ctm,(0,0,1,1)),Math.Max(mark.Width,(int)Math.Clamp(file.Num(mask?.Get("Width")),0,1e6)),Math.Max(mark.Height,(int)Math.Clamp(file.Num(mask?.Get("Height")),0,1e6)))
        {
            Visible = Visible(mark,ContentTrace.Mapped(mark.Ctm,(0,0,1,1))),Description = Description(mark)
        };
    }

    /// <summary>14.9.3. What is said in place of a picture, by its program or by the tags.</summary>
    string? Description(ContentTrace.Mark mark)
    {
        for (var part = mark.Within; part != null; part = part.Outer)
            if (part.Properties?.Get("Alt") is { } said && file.Text(said) is { Length:>0 } text) return text;
        if (reading.Tags is not { } tags || tags.Element(mark.Within,page.Page) is not { } element) return null;
        return tags.Around(element,"Figure","Formula") is { } figure && file.Text(figure.Get("Alt")) is { Length:>0 } own ? own : null;
    }

    PdfDrawingItem Drawing(ContentTrace.PathMark mark)
    {
        double half = mark.Stroke ? mark.Width/2 : 0;
        var box = (mark.Box.X-half,mark.Box.Y-half,mark.Box.R+half,mark.Box.T+half);
        return new(ContentTrace.Upright(mark.Ctm) ? PdfQuad.Of(Whole(ContentTrace.Mapped(mark.Ctm,box))) : Quad(mark.Ctm,box))
        {
            Visible = Visible(mark,PageSight.Box(mark)),Fill = mark.Fill ? Color(mark.Fills) : null,Line = mark.Stroke ? Color(mark.Strokes) : null,
            LineWidth = mark.Stroke ? Math.Round(mark.Width*Math.Sqrt(Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C)),3) : 0,
            Patterned = mark.Fill && mark.Fills?.Pattern != null || mark.Stroke && mark.Strokes?.Pattern != null
        };

        static uint? Color(ContentTrace.Paint? paint) => paint == null ? 0 : paint.Pattern != null ? null : paint.Color & 0xffffff;
        static PdfViewBox Whole((double X,double Y,double R,double T) box) => new(box.X,box.Y,box.R-box.X,box.T-box.Y);
    }

    PdfTextItem Text(Paragraph paragraph)
    {
        var first = paragraph.Lines[0];
        var (said,pieces) = reading.Say(paragraph);
        var runs = new List<PdfTextRun>();
        var cells = new List<TextRangeMap.Cell>();
        (PageReading.Style Style,bool Below,bool Through,int Start)? open = null;
        foreach (var piece in pieces)
        {
            if (piece.Letter is not { } letter || piece.End <= piece.Start) continue;
            cells.Add(Cell(letter,piece));
            if (letter.Blank && open == null) continue;
            var (below,through) = reading.Lined(letter);
            // Nothing else of a space can be seen.
            var own = letter.Blank ? open!.Value.Style : letter.Style;
            if (open is var (style,under,struck,start))
            {
                if (style == own && under == below && struck == through) continue;
                Close(style,under,struck,start,piece.Start);
            }
            open = (own,below,through,open == null ? 0 : piece.Start);
        }
        if (open is var (last,lined,crossed,from)) Close(last,lined,crossed,from,said.Length);
        double left = paragraph.Lines.Min(l => l.From), right = paragraph.Lines.Max(l => l.To);
        double top = paragraph.Lines.Max(l => l.Level+l.Above), bottom = paragraph.Lines.Min(l => l.Level+l.Below);
        var area = new PdfQuad(Corner(left,top),Corner(right,top),Corner(left,bottom),Corner(right,bottom));
        var seen = ContentTrace.Nothing;
        foreach (var line in paragraph.Lines)
            foreach (var letter in line.Letters)
                if (!letter.Blank && letter.Mark.Look != null) seen = ContentTrace.Union(seen,ContentTrace.Common(Around(line,letter),letter.Mark.Look!.Clip));
        return new(area,said)
        {
            Runs = runs,Lines = paragraph.Lines.ConvertAll(l => l.Area(l.From,l.To)),Alignment = paragraph.Alignment,Visible = Box(seen),
            Places = new(number,said,cells),Order = paragraph.Order
        };

        PdfPoint Corner(double along,double across) => first.At(along,across) is var (x,y) ? new(x,y) : default;

        void Close(PageReading.Style style,bool under,bool struck,int start,int end) => runs.Add(new(new(start,end-start),new()
        {
            Font = style.Font?.Family ?? "Arial",Size = style.Size,Bold = style.Bold,Italic = style.Italic,Underline = under,StrikeOut = struck,Color = style.Color & 0xffffff,
            Alignment = paragraph.Alignment
        }));

        static (double X,double Y,double R,double T) Around(PageReading.Line line,Letter letter) =>
            ContentTrace.Mapped(new(line.X,line.Y,line.Y,-line.X,0,0),(letter.From,line.Level+line.Below,letter.To,line.Level+line.Above));

        static TextRangeMap.Cell Cell(Letter letter,PageReading.Piece piece)
        {
            var (x,y,r,t) = Around(letter.Line,letter);
            return new(piece.Start,piece.End,new(x,y,r-x,t-y),(letter.X,letter.Y),letter.DirX,letter.DirY,letter.Advance,letter.Above,letter.Below,letter.Size);
        }
    }
}
