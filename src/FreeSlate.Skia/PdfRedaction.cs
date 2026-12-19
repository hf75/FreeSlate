using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>The default writes only solid black in marked regions. Document
/// reproduces supplied replacement graphics or labels, which are new content
/// to review in their own right. An unpainted area shows the white paper.</summary>
public enum PdfRedactionPaint { Black, Document }

public static partial class SkiaScene
{
    /// <summary>Apply all Redact annotations to an independent lossless image
    /// PDF. Discard annotations, fields, attachments, layers, signatures, source
    /// protection and metadata. Flatten currently visible page content. This
    /// removes regions only. Check for other occurrences before sharing.</summary>
    public static int WriteRedactedCopy(this PdfDocument source,Stream destination,
        PdfRedactionPaint paint=PdfRedactionPaint.Black,int dpi=144,string version="1.7",
        CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanSeek || !destination.CanWrite || destination.Position!=0 || destination.Length!=0)
            throw new ArgumentException("Expected a new empty seekable stream for redaction.",nameof(destination));
        if (dpi is <72 or >600) throw new ArgumentOutOfRangeException(nameof(dpi));
        if (!Enum.IsDefined(paint)) throw new ArgumentOutOfRangeException(nameof(paint));
        int count=0;
        IEnumerable<PdfRasterPage> Pages()
        {
            foreach (var sheet in source.RemovalSheets(paint==PdfRedactionPaint.Document,cancellationToken))
            {
                cancellationToken.ThrowIfCancellationRequested();
                count+=sheet.Count;
                yield return RedactSamples(sheet,dpi,cancellationToken);
            }
        }
        // The image writer builds a fresh object graph. No input identifiers,
        // stream references, page programs or source bytes go to that writer.
        PdfDocument.WriteRasterPages(destination,Pages(),version,cancellationToken);
        return count;
    }

    static PdfRasterPage RedactSamples(PdfRemovalSheet sheet,int dpi,CancellationToken token)
    {
        var scene=sheet.Contents;
        double w=Math.Ceiling(scene.Width*dpi/72),h=Math.Ceiling(scene.Height*dpi/72);
        if (!(w is >=1 and <=65536 && h is >=1 and <=65536 && w*h<=40_000_000))
            throw new InvalidDataException("Redaction raster limit.");
        int width=(int)w,height=(int)h;
        double sx=w/scene.Width,sy=h/scene.Height;
        var erased=new byte[width*height];
        long work=200_000_000;
        foreach (var region in sheet.Areas)
        {
            token.ThrowIfCancellationRequested();
            // The input rectangles are already in top-left page coordinates.
            // Round outward and include one extra sample along every edge.
            int X(double x)=>(int)Math.Clamp(x,0,w);
            int Y(double y)=>(int)Math.Clamp(y,0,h);
            int left=X(Math.Floor(region.Left*sx)-1),right=X(Math.Ceiling(region.Right*sx)+1);
            int first=Y(Math.Floor(region.Bottom*sy)-1),last=Y(Math.Ceiling(region.Top*sy)+1);
            if (left==right || first==last) continue;
            if (right<left || last<first || (work-=(long)(right-left)*(last-first))<0)
                throw new InvalidDataException("Invalid or excessive redaction coverage.");
            for (int line=first;line<last;line++)
                erased.AsSpan(line*width+left,right-left).Fill(1);
        }

        // Initialise every output byte to zero. A covered source pixel is
        // never copied, even as the backdrop of a transparent replacement.
        byte[] rgb=new byte[width*height*3];
        void Copy(PageScene page,bool replacement)
        {
            token.ThrowIfCancellationRequested();
            using var image=new SKBitmap(width,height,SKColorType.Rgba8888,SKAlphaType.Premul);
            if (image.IsNull) throw new InvalidDataException("Cannot allocate the redaction raster.");
            var stats=new SkiaStatistics();
            using (var canvas=new SKCanvas(image))
            {
                canvas.Clear(SKColors.White);
                canvas.Scale((float)(sx/PxPerPt),(float)(sy/PxPerPt));
                Draw(page,canvas,stats);
                canvas.Flush();
            }
            if (stats.Pictures!=0) throw new InvalidDataException("Image missing from redaction raster.");
            var pixels=image.GetPixelSpan();
            for (int y=0;y<height;y++)
            {
                token.ThrowIfCancellationRequested();
                var row=pixels.Slice(y*image.RowBytes,width*4);
                for (int x=0;x<width;x++)
                {
                    int i=y*width+x;
                    if ((erased[i]!=0)!=replacement) continue;
                    rgb[3*i]=row[4*x];
                    rgb[3*i+1]=row[4*x+1];
                    rgb[3*i+2]=row[4*x+2];
                }
            }
        }
        Copy(scene,false);
        if (sheet.Overlays is { } overlay) Copy(overlay,true);
        return new(width,height,rgb,"DeviceRGB",Dpi:dpi) { PagePoints=(scene.Width,scene.Height) };
    }
}