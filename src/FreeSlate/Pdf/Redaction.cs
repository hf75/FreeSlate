using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate
{
    internal sealed record PdfRemovalSheet(PageScene Contents, PageScene? Overlays,
        IReadOnlyList<PdfPageRectangle> Areas, int Count);

    public sealed partial class PdfDocument
    {
        /// <summary>Number of pending Redact annotations, including those
        /// hidden by flags or layers. This is not a content search.</summary>
        public int PendingRedactionCount
        {
            get
            {
                CheckExtraction();
                int count=0;
                foreach (var page in pages)
                    foreach (var entry in file.Array(page.Page.Get("Annots")))
                        if (file.Name(file.Dictionary(entry)?.Get("Subtype"))=="Redact")
                            count=checked(count+1);
                return count;
            }
        }

        // Only the raster exporter consumes this unsanitised scene. Use the
        // original CropBox (no viewer overrides), never an appearance's extent.
        internal IEnumerable<PdfRemovalSheet> RemovalSheets(bool overlays,CancellationToken token)
        {
            CheckExtraction();
            if (!AccessRights.CanModify || SignatureRestrictions.EffectivePermission!=null ||
                SignatureRestrictions.Transforms.Any(t=>t.Enforced && t.Method=="FieldMDP"))
                throw new UnauthorizedAccessException("PDF restrictions prohibit removal of page or field content.");
            if (!RequirementAssessment.CanPresent || HasXfa || file.RebuiltIndex)
                throw new NotSupportedException("Redaction requires a complete native PDF page tree.");
            int budget=250_000,removed=0;
            for (int number=1;number<=PageCount;number++)
            {
                token.ThrowIfCancellationRequested();
                var page=SourcePage(number);
                if (page.Rotation%90!=0 || !double.IsFinite(page.Width+page.Height))
                    throw new InvalidDataException("Invalid redaction page geometry.");
                var map=new PdfPageCoordinates(page.Transform,72);
                var regions=new List<PdfPageRectangle>();
                List<RemovalMark> marks=[];
                object? entries=file.Resolve(page.Page.Get("Annots"));
                if (entries is not (null or object?[]))
                    throw new InvalidDataException("Invalid annotation array.");
                foreach (var entry in (object?[]?)entries ?? [])
                {
                    if (--budget<0) throw new InvalidDataException("Redaction annotation limit.");
                    token.ThrowIfCancellationRequested();
                    if (file.Dictionary(entry) is not { Stream:null } d ||
                        file.Resolve(d.Get("Subtype")) is not string type)
                        throw new InvalidDataException("Cannot identify every annotation.");
                    if (type!="Redact") continue;
                    if (file.Resolve(d.Get("P")) is { } owner && owner!=page.Page)
                        throw new InvalidDataException("Inconsistent redaction page.");
                    if (file.Rectangle(d.Get("Rect")) is not [var x,var y,var r,var t] ||
                        !double.IsFinite(x+y+r+t) || x>=r || y>=t)
                        throw new InvalidDataException("Invalid redaction rectangle.");
                    var mark=new RemovalMark(d,x,y,[]);
                    marks.Add(mark);
                    void Area(double l,double b,double right,double top)
                    {
                        if (--budget<0) throw new InvalidDataException("Redaction region limit.");
                        if (l>=right || b>=top || !double.IsFinite(l+b+right+top))
                            throw new InvalidDataException("Invalid redaction extent.");
                        var (a,c)=map.ToDevice(l,b);
                        var (e,f)=map.ToDevice(right,top);
                        if (!double.IsFinite(a+c+e+f) || a==e || c==f)
                            throw new InvalidDataException("Unrepresentable redaction extent.");
                        // Cover every point in each quad, including both
                        // widespread vertex orders. Keep the gaps between quads.
                        mark.Boxes.Add(new(l,b,right,top));
                        regions.Add(new(Math.Min(a,e),Math.Min(c,f),Math.Max(a,e),Math.Max(c,f)));
                    }
                    var points=file.Resolve(d.Get("QuadPoints"));
                    if (points==null) Area(x,y,r,t);
                    else
                    {
                        if (points is not object?[] coordinates || coordinates.Length==0 || coordinates.Length%8!=0)
                            throw new InvalidDataException("Incomplete redaction quadrilateral.");
                        double Value(int i)=>file.Resolve(coordinates[i]) is double n && double.IsFinite(n)
                            ? n : throw new InvalidDataException("Invalid redaction coordinate.");
                        for (int i=0;i<coordinates.Length;i+=8)
                        {
                            double left=Value(i),bottom=Value(i+1),right=left,top=bottom;
                            for (int j=2;j<8;j+=2)
                            {
                                double u=Value(i+j),v=Value(i+j+1);
                                left=Math.Min(left,u); bottom=Math.Min(bottom,v);
                                right=Math.Max(right,u); top=Math.Max(top,v);
                            }
                            Area(left,bottom,right,top);
                        }
                    }
                }
                PageScene Draw(List<RemovalMark>? paint)=>new Interpreter(file,fonts,hidden,page,_=>null)
                {
                    SuppressAnnotations=true,RemovalOverlays=paint,SelectedOutputIntent=OutputIntentIndex,
                    ShadingDpi=ShadingDpi,LayerUsage="View",TraceToken=token
                }.Render(number).Scene;
                removed+=marks.Count;
                yield return new(Draw(null),overlays && marks.Count!=0 ? Draw(marks) : null,regions,marks.Count);
            }
            if (removed==0) throw new InvalidOperationException("The document has no pending redaction annotation.");
        }
    }
}

namespace FreeSlate.Pdf
{
    internal sealed record RemovalMark(Dict Annotation,double OriginX,double OriginY,List<PdfPageRectangle> Boxes);

    sealed partial class Interpreter
    {
        internal bool SuppressAnnotations { get; init; }
        internal List<RemovalMark>? RemovalOverlays { get; init; }

        // This interpreter draws a separate white-backed image. It never has
        // access to the first image as a backdrop or an unmasked page stream.
        void PaintRemovalOverlays(State state,List<RemovalMark> marks)
        {
            int budget=1_000_000;
            foreach (var mark in marks)
            {
                TraceToken.ThrowIfCancellationRequested();
                var d=mark.Annotation;
                object? Get(string key)=>file.Resolve(d.Get(key));
                if (Get("RO") is { } raw)
                {
                    if (raw is not Dict { Stream:not null } form || !file.ValidAppearanceForm(form))
                        throw new InvalidDataException("Invalid redaction overlay form.");
                    var clips=mark.Boxes.Select(b=>Rect(b.Left,b.Bottom,b.Right-b.Left,b.Top-b.Bottom));
                    var s=Clip(state,[new(string.Join(" ",clips),state.Ctm)]);
                    var move=Matrix.Translate(mark.OriginX,mark.OriginY);
                    Form(s with { Ctm=s.Ctm.Then(move) },form,page.Resources,appearanceGroup:true,kind:"Appearance");
                    continue;
                }
                uint? color=null;
                if (Get("IC") is { } fill)
                {
                    if (fill is not object?[] {Length:3} rgb ||
                        rgb.Any(v=>file.Resolve(v) is not double a || !(a>=0 && a<=1)))
                        throw new InvalidDataException("Invalid redaction interior colour.");
                    color=AnnotationColor(fill);
                }
                if (Get("OverlayText") is not (null or byte[]) ||
                    Get("Repeat") is not (null or bool) || Get("Q") is not (null or 0d or 1d or 2d))
                    throw new InvalidDataException("Invalid redaction text settings.");
                string label=file.Text(d.Get("OverlayText"));
                if (label.Length>65536 || label.Length>0 && Get("DA") is not byte[])
                    throw new InvalidDataException("Missing or unsupported redaction appearance.");
                var style=label.Length==0 ? null : AppearanceStyle(d,file.Dictionary(file.Catalog.Get("AcroForm")))
                    with { Align=(int)file.Num(d.Get("Q")) };
                foreach (var box in mark.Boxes)
                {
                    double x=box.Left,y=box.Bottom,w=box.Right-x,h=box.Top-y;
                    var bounds=new VectorGeometry(Rect(x,y,w,h),state.Ctm);
                    if (color!=null) Emit(state,new VectorPath(bounds,color));
                    if (style==null) continue;
                    var s=Clip(state,[bounds]);
                    if (Get("Repeat") is true)
                    {
                        var repeated=style with { Size=style.Size>0 ? style.Size : Math.Min(12,h*.8) };
                        double advance=0;
                        foreach (var ch in label.EnumerateRunes())
                            advance+=LabelLetter(repeated,ch).Horizontal(repeated.Size);
                        double step=repeated.Leading>0 ? repeated.Leading : repeated.Size*1.2;
                        if (!(step>0 && double.IsFinite(advance) && advance>0))
                            throw new InvalidDataException("Invalid repeated redaction text geometry.");
                        double nx=Math.Max(1,Math.Ceiling(w/advance)),ny=Math.Max(1,Math.Ceiling(h/step));
                        if (!(nx*ny*(label.Length+1)<=budget))
                            throw new InvalidDataException("Redaction label repetition limit.");
                        budget-=(int)(nx*ny)*(label.Length+1);
                        string row=string.Join(' ',Enumerable.Repeat(label,(int)nx));
                        for (int j=0;j<(int)ny;j++)
                            DrawTextBox(s,repeated,row,x,y+h-(j+1)*step,w,step);
                    }
                    else
                    {
                        if ((budget-=label.Length)<0) throw new InvalidDataException("Redaction label limit.");
                        DrawTextBox(s,style,label,x,y,w,h,multiline:true);
                    }
                }
            }
        }
    }
}