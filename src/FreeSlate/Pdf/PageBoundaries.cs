using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

/// <summary>The output frame. CropBox is the ordinary screen and print default.</summary>
public enum PdfPageBox { CropBox, MediaBox, BleedBox, TrimBox, ArtBox }

/// <summary>DeviceRGB packed as 0xRRGGBB. Line width and dash distances
/// use default user space units before page rotation and UserUnit scaling.</summary>
public sealed record PdfBoxStyle(uint Rgb=0,double Width=1,bool Dashed=false,IReadOnlyList<double>? Dash=null);

/// <summary>Effective geometry clipped to the media box. Bounds is null for
/// an empty intersection. A defaulted box has no guideline of its own.</summary>
public sealed record PdfPageBoundary(PdfPageBox Box,bool Defined,PdfPageRectangle? Bounds,
    PdfBoxStyle? Style,bool Custom);

public sealed partial class PdfDocument
{
    static (double Width,double Height,Matrix Transform) PageFrame(PdfPageRectangle bounds,double unit,int angle)
    {
        double w=(bounds.Right-bounds.Left)*unit,h=(bounds.Top-bounds.Bottom)*unit;
        if (!(unit>0 && w>0 && h>0 && w<=1e6 && h<=1e6)) throw new InvalidDataException("Invalid PDF page bounds.");
        var map=angle switch
        {
            90 => new Matrix(0,1,1,0,0,0),
            180 => new Matrix(-1,0,0,1,w,0),
            270 => new Matrix(0,-1,-1,0,h,w),
            _ => new Matrix(1,0,0,-1,0,h)
        };
        if (angle is 90 or 270) (w,h)=(h,w);
        return (w,h,map.Then(Matrix.Scale(unit,unit)).Then(Matrix.Translate(-bounds.Left,-bounds.Bottom)));
    }

    (PdfPageRectangle? Bounds,bool Defined) Boundary(PdfPage page,PdfPageBox box)
    {
        double[] media=page.MediaBox;
        if (media.Length!=4) throw new InvalidDataException("Missing page media bounds.");
        var raw=box switch
        {
            PdfPageBox.MediaBox=>media,
            PdfPageBox.CropBox=>page.CropBox,
            PdfPageBox.BleedBox or PdfPageBox.TrimBox or PdfPageBox.ArtBox=>file.Rectangle(page.Page.Get(box.ToString())),
            _=>throw new ArgumentOutOfRangeException(nameof(box))
        };
        bool specified=box==PdfPageBox.CropBox ? page.HasCrop : raw.Length==4;
        if (!specified && box!=PdfPageBox.CropBox) raw=page.CropBox;
        if (raw.Length!=4) raw=media;
        var rectangle=new PdfPageRectangle(Math.Max(media[0],raw[0]),Math.Max(media[1],raw[1]),
            Math.Min(media[2],raw[2]),Math.Min(media[3],raw[3]));
        return (rectangle.Right>rectangle.Left && rectangle.Top>rectangle.Bottom ? rectangle : null,specified);
    }

    PdfPage FramedPage(int number,PdfPageBox box)
    {
        var original=SourcePage(number);
        if (box==PdfPageBox.CropBox) return original;
        var b=Boundary(original,box).Bounds ?? throw new InvalidDataException("Empty page boundary.");
        var (w,h,transform)=PageFrame(b,file.Num(original.Page.Get("UserUnit"),1),original.Rotation);
        return original with { Width=w,Height=h,Transform=transform,CropBox=[b.Left,b.Bottom,b.Right,b.Top] };
    }

    /// <summary>Physical size in points after clipping, page scaling and rotation.</summary>
    public (double Width,double Height) Size(int number,PdfPageBox box)
    {
        var frame=FramedPage(number,box);
        return (frame.Width,frame.Height);
    }

    public PdfPageResult ReadPage(int number,PdfPageBox box)
    {
        CheckExtraction();
        return RenderPage(FramedPage(number,box),number,false);
    }

    static bool ValidPattern(IReadOnlyList<double> pattern) => pattern.Count<=4096 &&
        (pattern.Count==0 || pattern.Any(n=>n>0)) && pattern.All(n=>double.IsFinite(n) && n>=0);

    /// <summary>Resolve the page's five output frames and its optional
    /// display styles. Current application defaults apply only when the
    /// entire style entry for a defined boundary is absent.</summary>
    public IReadOnlyList<PdfPageBoundary> PageBoundaries(int number,
        IReadOnlyDictionary<PdfPageBox,PdfBoxStyle>? defaults=null)
    {
        var page=Page(number);
        void Error(string key,string detail) => file.Violation("14.11.2.2","guideline."+key,detail);
        var raw=file.Resolve(page.Page.Get("BoxColorInfo"));
        Dict? colors=raw is Dict {Stream:null} dictionary ? dictionary : null;
        if (raw!=null && colors==null) Error("dictionary","Expected a box colour information dictionary.");
        List<PdfPageBoundary> entries=[];
        foreach (var box in new[]{PdfPageBox.MediaBox,PdfPageBox.CropBox,PdfPageBox.BleedBox,
                                   PdfPageBox.TrimBox,PdfPageBox.ArtBox})
        {
            var (rect,defined)=Boundary(page,box);
            if (!defined || box==PdfPageBox.MediaBox)
            {
                entries.Add(new(box,defined,rect,null,false));
                continue;
            }
            var value=file.Resolve(colors?.Get(box.ToString()));
            if (value is not Dict { Stream:null } style)
            {
                if (value!=null) Error("style","Expected a box style dictionary.");
                var fallback=defaults?.GetValueOrDefault(box) ?? new();
                var pattern=fallback.Dash ?? [3d];
                if (fallback.Rgb>0xffffff || !double.IsFinite(fallback.Width) || fallback.Width<0 || !ValidPattern(pattern))
                    throw new ArgumentException("Invalid page boundary default style.",nameof(defaults));
                entries.Add(new(box,true,rect,fallback with { Dash=Array.AsReadOnly(pattern.ToArray()) },false));
                continue;
            }
            uint rgb=0;
            if (file.Resolve(style.Get("C")) is { } color)
            {
                if (color is object?[] {Length:3} items && items.All(v=>file.Resolve(v) is double n && n>=0 && n<=1))
                    foreach (var item in items) rgb=(rgb<<8)|(uint)Math.Round(file.Num(item)*255);
                else Error("color","Guideline colours require three RGB numbers from 0 to 1.");
            }
            double width=1;
            if (file.Resolve(style.Get("W")) is { } line)
            {
                if (line is double n && n>=0) width=n;
                else Error("width","Expected a nonnegative guideline width.");
            }
            object? type=file.Resolve(style.Get("S"));
            if (type is not (null or "S" or "D")) Error("line","Expected a solid or dashed guideline.");
            double[] dash=[3];
            if (file.Resolve(style.Get("D")) is { } strokes)
            {
                if (strokes is object?[] {Length:<=4096} series && series.All(v=>file.Resolve(v) is double) &&
                    ValidPattern(file.Numbers(series))) dash=file.Numbers(series);
                else Error("dash","Expected only dash lengths without a phase.");
            }
            entries.Add(new(box,true,rect,new(rgb,width,type is "D",Array.AsReadOnly(dash)),true));
        }
        return entries.AsReadOnly();
    }

    void ChangeBoxStyles(Dict page,Dict changes,IReadOnlyDictionary<PdfPageBox,PdfBoxStyle?> styles,string target)
    {
        if (string.CompareOrdinal(target,"1.4")<0)
            throw new NotSupportedException("Page box guidelines require PDF 1.4.");
        var raw=file.Resolve(page.Get("BoxColorInfo"));
        if (raw!=null && raw is not Dict { Stream:null })
            throw new InvalidDataException("Malformed page box style dictionary.");
        var colors=ObjectPlan.Copy(raw as Dict);
        bool changed=false;
        foreach (var (box,style) in styles)
        {
            if (box is not (PdfPageBox.CropBox or PdfPageBox.BleedBox or PdfPageBox.TrimBox or PdfPageBox.ArtBox))
                throw new ArgumentException("Expected a crop, bleed, trim or art box.",nameof(styles));
            string name=box.ToString();
            if (style==null)
            {
                changed|=colors.Remove(name);
                continue;
            }
            if (style.Rgb>0xffffff || !double.IsFinite(style.Width) || style.Width<0 ||
                style.Dash!=null && !ValidPattern(style.Dash))
                throw new ArgumentException("Invalid boundary guideline parameters.",nameof(styles));
            var record=ObjectPlan.Copy(file.Dictionary(colors.Get(name)),"C","W","S","D");
            double Channel(int shift)=>((style.Rgb>>shift)&255)/255d;
            record["C"]=new object[] { Channel(16),Channel(8),Channel(0) };
            record["W"]=style.Width;
            record["S"]=style.Dashed ? "D" : "S";
            if (style.Dash!=null) record["D"]=style.Dash.Cast<object>().ToArray();
            colors[name]=record;
            changed=true;
        }
        if (changed) changes["BoxColorInfo"]=colors.Count==0 ? null : colors;
    }

    void CheckBoundaryStyles()
    {
        var report=file.Diagnostics!;
        var saved=(report.Page,report.ObjectNumber);
        try
        {
            int remaining=2_000_000;
            bool needTrimCheck=file.Version=="2.0";
            for (int i=0;i<pages.Count;i++)
            {
                var page=pages[i];
                report.Cancellation.ThrowIfCancellationRequested();
                (report.Page,report.ObjectNumber)=(i+1,page.Page.Number);
                if (page.Page.Get("BoxColorInfo")!=null) PageBoundaries(i+1);
                if (needTrimCheck && page.Page.Get("Annots")!=null)
                    needTrimCheck=!PrinterMarkOverlapsTrim(page,report,ref remaining);
            }
        }
        finally { (report.Page,report.ObjectNumber)=saved; }
    }

    /// <summary>Render the media with the selected visual guides. These marks
    /// are isolated from normal page, print and incremental-save operations.</summary>
    public PdfPageResult ReadBoundaryPreview(int number,IReadOnlySet<PdfPageBox>? show=null,
        IReadOnlyDictionary<PdfPageBox,PdfBoxStyle>? defaults=null)
    {
        CheckExtraction();
        return DisplayBoundaryPreview(number,show,defaults);
    }

    internal PdfPageResult DisplayBoundaryPreview(int number,IReadOnlySet<PdfPageBox>? show=null,
        IReadOnlyDictionary<PdfPageBox,PdfBoxStyle>? defaults=null)
    {
        var page=FramedPage(number,PdfPageBox.MediaBox);
        var result=RenderPage(page,number,false);
        var root=result.Scene.Items.OfType<VectorCanvas>().Single();
        foreach (var boundary in PageBoundaries(number,defaults))
        {
            if (boundary.Bounds is not { } box || boundary.Style is not { } style ||
                show!=null && !show.Contains(boundary.Box)) continue;
            var path=FormattableString.Invariant($"M{box.Left} {box.Bottom} H{box.Right} V{box.Top} H{box.Left} Z");
            double[] dash=style.Dashed ? style.Dash!.ToArray() : [];
            if (dash.Length%2!=0) dash=[..dash,..dash];
            var pen=new VectorPen(0xff000000|style.Rgb,style.Width,0,0,10,dash,0);
            root.Marks.Add(new VectorPath(new(path,page.Transform),null,pen));
        }
        return result;
    }
}
