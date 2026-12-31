using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Odf;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

/// <summary>Makes pictures of what is drawn on a page, for the places where a document of Office can hold no shapes. They consist of lines and areas as well.</summary>
sealed class FlowSketch(FlowDocument flow,CancellationToken token)
{
    readonly Dictionary<(Dict,uint),(byte[] Data,(double X,double Y,double R,double T) Part)> pictures = [];

    /// <summary>The file of a picture, and which part of it is left if its edges are not seen.</summary>
    internal (byte[] Data,(double X,double Y,double R,double T) Part) Bytes(FlowMark own,ContentTrace.ImageMark image)
    {
        uint tint = image.Fills is { Pattern:null } paint ? paint.Color : 0xff000000;
        if (!pictures.TryGetValue((image.Image,tint),out var known))
        {
            try
            {
                known = flow.Document.Exported(own,tint,token);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { known = ([],default); }
            pictures[(image.Image,tint)] = known;
        }
        return known;
    }

    /// <summary>The outlines of letters.</summary>
    internal IEnumerable<FlowMark> Drawn(IEnumerable<PageReading.Letter> letters)
    {
        var item = new PdfDrawingItem(default);
        foreach (var letter in letters)
        {
            token.ThrowIfCancellationRequested();
            if (letter.Blank || letter.Traced.Shape is not { } outline) continue;
            var mark = new ContentTrace.PathMark(0,outline.Place,true,false,false,null,default) { Path = outline.Path, Fills = (letter.Mark.Mode & 3) == 1 ? letter.Mark.Strokes : letter.Mark.Fills };
            if (Pieces(mark) is { Count:>1 } pieces) yield return new(null!,mark,item,Box(pieces),new HashSet<Dict>());
        }
    }

    /// <summary>A part of a page as a metafile, or none if nothing is seen there.</summary>
    internal byte[]? Draw(IEnumerable<FlowMark> marks,(double X,double Y,double R,double T) box)
    {
        double wide = box.R-box.X, high = box.T-box.Y;
        if (!(wide*high > .01)) return null;
        var items = new List<SceneItem>();
        var all = box;
        foreach (var own in marks)
        {
            token.ThrowIfCancellationRequested();
            all = ContentTrace.Union(all,own.Box);
            if (own.Mark is ContentTrace.ImageMark image)
            {
                // From the unit square, whose upper side is the picture's.
                var (bytes,share) = Bytes(own,image);
                if (bytes.Length == 0) continue;
                var place = new Matrix(share.R-share.X,0,0,share.Y-share.T,share.X,1-share.Y);
                items.Add(new TransformItem(Pixels(image.Ctm.Then(place)),[new ImageItem(Pictures.Keep(this,OfficeParts.Kind(bytes).Type,bytes),0,0,96/72d,96/72d)]));
                continue;
            }
            if (own.Mark is not ContentTrace.PathMark mark || mark.Path == null || own.Box.R <= own.Box.X && own.Box.T <= own.Box.Y) continue;
            RgbColor? fill = !mark.Fill || mark.FillAlpha <= 0 || mark is { Fills.Pattern: { Stream:not null } pattern } && !own.Tiles.Contains(pattern) ? null : Shown(mark.Fills,() => Toned(own) ?? 0xd9d9d9,mark.FillAlpha);
            RgbColor? stroke = !mark.Stroke || mark.StrokeAlpha <= 0 ? null : Shown(mark.Strokes,static () => 0x808080,mark.StrokeAlpha);
            if (fill == null && stroke == null) continue;
            SceneItem item = new TransformItem(Pixels(mark.Ctm),[new PathsItem([new(mark.Path,fill,stroke,mark.Width) { EvenOdd = mark.EvenOdd, Round = mark is { Cap:1, Join:1 }, Dashes = mark.Dash.Any(d => d > 0) && mark.Dash.Length%2 == 0 ? mark.Dash : [] }])]);
            var whole = ContentTrace.Nothing;
            foreach (var (px,py) in ContentTrace.Covered(mark)) whole = ContentTrace.Around(whole,px,py);
            if ((own.Box.X > whole.X+.3 || own.Box.Y > whole.Y+.3 || own.Box.R < whole.R-.3 || own.Box.T < whole.T-.3))
                item = new ClipItem(own.Box.X,own.Box.Y,own.Box.R-own.Box.X,own.Box.T-own.Box.Y,[item]);
            items.Add(item);
        }
        if (all.X < box.X-.5 || all.Y < box.Y-.5 || all.R > box.R+.5 || all.T > box.T+.5) items = [new ClipItem(box.X,box.Y,wide,high,items)];
        return items.Count == 0 ? null : MetafileWriter.Write([new TransformItem(Pixels(Matrix.Translate(-box.X,-box.Y)),items)],wide,high,word:true);

        // The ways of a transformation count in pixels, everything else in points.
        static Matrix Pixels(Matrix m) => m with { E = m.E*96/72, F = m.F*96/72 };

        // The color that a pattern has from afar.
        uint? Toned(FlowMark own) => flow.Document.Tiled(own,token)?.Color ?? flow.Document.Gradient(own,token)?.At(.5);

        static RgbColor? Shown(ContentTrace.Paint? paint,Func<uint> otherwise,double alpha)
        {
            uint color = FlowSheet.Plain(paint is { Pattern:not null } ? otherwise() : paint?.Color ?? 0);
            return new((color >> 16 & 255)/255d,(color >> 8 & 255)/255d,(color & 255)/255d,Math.Min(alpha,1));
        }
    }

    internal static List<PathData.Piece>? Pieces(ContentTrace.PathMark mark)
    {
        try
        {
            return PathData.Read(mark.Path!,mark.Ctm);
        }
        catch (FormatException) { return null; }
    }

    internal static (double X,double Y,double R,double T) Box(List<PathData.Piece> pieces)
    {
        var box = ContentTrace.Nothing;
        foreach (var piece in pieces)
        {
            if (piece.Kind == 'Z') continue;
            box = ContentTrace.Around(box,piece.First.X,piece.First.Y);
            if (piece.Kind == 'C') box = ContentTrace.Around(ContentTrace.Around(box,piece.Second.X,piece.Second.Y),piece.End.X,piece.End.Y);
        }
        return box;
    }
}
