using FreeSlate.Rendering;

namespace FreeSlate.Skia;

/// <summary>Candidate layout BBox in default user space. An author may
/// inspect the measurements before supplying PdfStructureEdit.LayoutBounds.</summary>
public sealed record PdfStructureBoundsProposal(int Element,int Page,int MarkedSequences,int Dpi,PdfPageRectangle Bounds);

public static class PdfStructureCoverage
{
    /// <summary>Measure isolated marked paint on one visible page.
    /// Returns null for missing or ambiguous geometry, external object
    /// ownership, optional content, empty coverage or inconsistent edges.
    /// The caller chooses whether to retain a proposed rectangle.</summary>
    public static PdfStructureBoundsProposal? Propose(PdfDocument document,int element,int dpi=144,
        CancellationToken token=default)
    {
        ArgumentNullException.ThrowIfNull(document);
        if (dpi is <1 or >9600) throw new ArgumentOutOfRangeException(nameof(dpi));
        token.ThrowIfCancellationRequested();
        if (document.StructureBoundsScene(element,token) is not { } source ||
            source.Scene.Items is not [VectorCanvas canvas]) return null;

        var stack=new Stack<List<VectorMark>>();
        stack.Push(canvas.Marks);
        int budget=1_000_000;
        while (stack.TryPop(out var marks))
            foreach (var mark in marks)
            {
                token.ThrowIfCancellationRequested();
                if (--budget<0) return null;
                switch (mark)
                {
                    case VectorGroup { Mask:null, Opacity:1, Blend:"normal" } group:
                        stack.Push(group.Children);
                        break;
                    case VectorPath { Gradient:null }:
                    case VectorImage { Opacity:1, SoftMaskInPixels:false }:
                    case VectorLink:
                        break;
                    default: return null;
                }
            }

        // A vector envelope can overstate partially transparent or masked
        // paint, and sampling alone can miss a very thin stroke. Only
        // propose an enclosing box if both agree within one sample.
        var scene=source.Scene;
        var coverage=PdfMarkedCoverage.Raster(scene.Width,scene.Height,dpi,token,()=>scene);
        if (coverage.Bounds is not { } pixels) return null;
        var vector=PdfContentBounds.Measure(scene);
        double x0=vector.Left,y0=vector.Top,x1=x0+vector.Width,y1=y0+vector.Height;
        double a=pixels.Left,b=pixels.Top,c=a+pixels.Width,d=b+pixels.Height;
        double tolerance=72d/dpi+1e-5;
        if (!(Math.Abs(x0-a)<=tolerance && Math.Abs(y0-b)<=tolerance &&
              Math.Abs(x1-c)<=tolerance && Math.Abs(y1-d)<=tolerance)) return null;
        // Include each partly covered pixel, even if its coverage is
        // below the rasterizer's threshold. Stop at the visible page.
        double step=72d/dpi;
        double Lower(double edge)=>Math.Max(0,Math.Floor(edge/step)*step);
        double Upper(double edge,double limit)=>Math.Min(limit,Math.Ceiling(edge/step)*step);
        var coordinates=document.PageCoordinates(source.Page);
        var (p,q)=coordinates.ToUser(Lower(Math.Min(x0,a)),Lower(Math.Min(y0,b)));
        var (r,s)=coordinates.ToUser(Upper(Math.Max(x1,c),scene.Width),Upper(Math.Max(y1,d),scene.Height));
        if (!(double.IsFinite(p) && double.IsFinite(q) && double.IsFinite(r) && double.IsFinite(s)) ||
            p==r || q==s) return null;
        return new(element,source.Page,source.Count,dpi,new(Math.Min(p,r),Math.Min(q,s),Math.Max(p,r),Math.Max(q,s)));
    }
}
