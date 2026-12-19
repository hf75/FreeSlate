using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>12.3.2.2. Bounds for FitB, FitBH and FitBV from the retained
/// page marks, in displayed points. Exclude the paper and link hit areas.</summary>
public static class PdfContentBounds
{
    static SKMatrix Transform(Html.Matrix m) =>
        new((float)m.A,(float)m.C,(float)m.E,(float)m.B,(float)m.D,(float)m.F,0,0,1);

    static SKPath? Path(VectorGeometry geometry)
    {
        var path = SKPath.ParseSvgPathData(geometry.Data);
        if (path == null) return null;
        if (geometry.EvenOdd) path.FillType = SKPathFillType.EvenOdd;
        return path;
    }

    static SKRect Intersection(SKRect a,SKRect b) => new(Math.Max(a.Left,b.Left),Math.Max(a.Top,b.Top),
        Math.Min(a.Right,b.Right),Math.Min(a.Bottom,b.Bottom));

    public static PdfViewBox Measure(PageScene scene)
    {
        var page = new PdfViewBox(0,0,scene.Width,scene.Height);
        var crop = SKRect.Create((float)page.Width,(float)page.Height);
        SKRect? bounds = null;
        int visits = 0, curves = 0;
        // A tight bound on an affine-transformed curve is not necessarily
        // the transformed bounding rectangle of the original path.
        void Add(SKRect box,SKRect clip)
        {
            var b = Intersection(box,clip);
            if (b.Width < 0 || b.Height < 0 || !float.IsFinite(b.Left+b.Top+b.Right+b.Bottom)) return;
            bounds = bounds is not { } a ? b : new(Math.Min(a.Left,b.Left),Math.Min(a.Top,b.Top),
                Math.Max(a.Right,b.Right),Math.Max(a.Bottom,b.Bottom));
        }
        void AddPath(SKPath path,SKRect clip,SKPath? boundary)
        {
            if (path.IsEmpty) return;
            var box = path.TightBounds;
            if (boundary != null && box.IntersectsWith(clip) &&
                path.PointCount+boundary.PointCount < 8192 &&
                (curves+=path.PointCount+boundary.PointCount) < 500_000)
            {
                using var clipped = path.Op(boundary,SKPathOp.Intersect);
                if (clipped is { IsEmpty:true }) return;
                if (clipped != null) box = clipped.TightBounds;
            }
            Add(box,clip);
        }
        void Visit(List<VectorMark> marks,SKRect clip,SKPath? boundary)
        {
            foreach (var mark in marks)
            {
                if (++visits > 2_000_000) { bounds=crop; return; }
                if (bounds == crop) return;
                switch (mark)
                {
                    case VectorGroup group:
                    {
                        if (group.Clip == null)
                        {
                            Visit(group.Children,clip,boundary);
                            break;
                        }
                        using var outline = new SKPath();
                        foreach (var part in group.Clip)
                        {
                            using var shape = Path(part);
                            if (shape == null) continue;
                            shape.Transform(Transform(part.Transform));
                            outline.AddPath(shape);
                            if (part.EvenOdd) outline.FillType=SKPathFillType.EvenOdd;
                        }
                        var region = Intersection(clip,outline.TightBounds);
                        if (outline.IsEmpty || !(region.Width > 0 && region.Height > 0)) break;
                        using var nested = boundary != null && boundary.PointCount+outline.PointCount < 8192 &&
                            (curves+=boundary.PointCount+outline.PointCount) < 500_000
                            ? outline.Op(boundary,SKPathOp.Intersect) : null;
                        Visit(group.Children,region,nested ?? outline);
                        break;
                    }
                    case VectorPath p:
                    {
                        using var shape = Path(p.Shape);
                        if (shape == null) break;
                        var m = Transform(p.Shape.Transform);
                        if (p.Stroke is { Width:>0 } pen)
                        {
                            using var paint = new SKPaint { Style=SKPaintStyle.Stroke,StrokeWidth=(float)pen.Width,
                                StrokeCap=(SKStrokeCap)pen.Cap, StrokeJoin=(SKStrokeJoin)pen.Join, StrokeMiter=(float)pen.Miter };
                            using var dash = pen.Dash.Length == 0 ? null :
                                SKPathEffect.CreateDash(pen.Dash.Select(x => (float)x).ToArray(),(float)pen.Offset);
                            paint.PathEffect=dash;
                            using var stroke = paint.GetFillPath(shape);
                            if (stroke != null)
                            {
                                stroke.Transform(m);
                                AddPath(stroke,clip,boundary);
                            }
                        }
                        if (p.Fill != null || p.Gradient != null || p.Stroke?.Width == 0)
                        {
                            shape.Transform(m);
                            if (p.Stroke?.Width == 0) Add(shape.TightBounds,clip);
                            else AddPath(shape,clip,boundary);
                        }
                        break;
                    }
                    case VectorImage image:
                    {
                        using var shape = new SKPath();
                        shape.AddRect(SKRect.Create(1,1));
                        shape.Transform(Transform(image.Transform));
                        AddPath(shape,clip,boundary);
                        break;
                    }
                    case VectorTile:
                        Add(clip,crop);
                        break;
                }
            }
        }
        foreach (var vector in scene.Items.OfType<VectorCanvas>()) Visit(vector.Marks,crop,null);
        if (bounds is not {Width:>0,Height:>0} b) return page;
        return new(b.Left,b.Top,b.Width,b.Height);
    }
}
