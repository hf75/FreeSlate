using System.IO.Compression;
using System.Text;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>Opaque print output in a calibrated colour space. The regular
/// path uses the PDF alternate for spot colours. A press proof fixes the
/// available inks before compositing. Spot colours are packed sRGB triples.</summary>
public sealed record PdfPostScriptOptions
{
    public int Dpi { get; init; } = 300;
    public PdfPageBox Box { get; init; } = PdfPageBox.CropBox;
    public bool SimulatePress { get; init; }
    public IReadOnlyDictionary<string,uint>? SpotColors { get; init; }
    public PdfColorProfile? DeviceProfile { get; init; }
    public bool UseOutputIntent { get; init; }
}

public sealed record PdfPostScriptPage(int Page,double Width,double Height,int Columns,int Rows,
    bool PressProof,IReadOnlyList<string> Limitations);

public static partial class SkiaScene
{
    /// <summary>Flatten Print usage to an opaque, calibrated Level 3 PostScript
    /// job. The caller supplies an empty destination and retains both streams.
    /// No source PostScript, field values, names or actions are copied as code.</summary>
    public static IReadOnlyList<PdfPostScriptPage> WritePostScript(this PdfDocument source,Stream destination,
        PdfPostScriptOptions? options=null,IEnumerable<int>? pages=null,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        cancellationToken.ThrowIfCancellationRequested();
        source.CheckExtraction();
        if (!source.AccessRights.CanPrintHighQuality || !source.AccessRights.CanPrint)
            throw new UnauthorizedAccessException("PostScript export requires high-quality printing permission.");
        if (!destination.CanWrite || destination.CanSeek && (destination.Position!=0 || destination.Length!=0))
            throw new ArgumentException("Expected an empty writable stream.",nameof(destination));
        options ??= new();
        if (options.Dpi is <1 or >9600 || !Enum.IsDefined(options.Box))
            throw new ArgumentOutOfRangeException(nameof(options),"Invalid PostScript resolution or page box.");
        if (options.DeviceProfile!=null && options.UseOutputIntent)
            throw new ArgumentException("Select only one destination profile.",nameof(options));
        var job=new OpaqueJob(source,options,cancellationToken);
        return job.Write(destination,pages ?? Enumerable.Range(1,source.PageCount));
    }

    sealed class OpaqueJob(PdfDocument source,PdfPostScriptOptions options,CancellationToken token)
    {
        const int MaxJob=256*1024*1024;
        // The ABC inputs are sRGB code values, not linear components.
        // Decode to linear light. The columns are the Bradford-adapted
        // sRGB primaries at the ICC D50 white point, so device adaptation
        // cannot introduce a second D65 to D50 conversion.
        const string Header="""
            %!PS-Adobe-3.0
            %%Creator: FreeSlate
            %%LanguageLevel: 3
            %%DocumentData: Clean7Bit
            %%Pages: (atend)
            %%BoundingBox: (atend)
            %%EndComments
            %%BeginProlog
            /FSColour {
              4 dict begin
              /FSLinear { dup 0.04045 le { 12.92 div } { 0.055 add 1.055 div 2.4 exp } ifelse } bind def
              [/CIEBasedABC <<
                 /WhitePoint [0.9642 1 0.8249]
                 /RangeLMN [0 1 0 1 0 1]
                 /DecodeABC [/FSLinear load dup dup]
                 /MatrixABC [0.4360412516 0.2224845402 0.0139201875
                             0.3851129108 0.7169050786 0.0970672387
                             0.1430458376 0.0606103812 0.7139125738]
              >>] setcolorspace
              end
            } bind def
            % Use the same device-pixel rounding for the paper and its paint.
            /FSSnap { dup 0 lt { neg round 1 max neg } { round 1 max } ifelse } bind def
            /FSPaper { aload pop dtransform FSSnap exch FSSnap exch idtransform 2 array astore } bind def
            %%EndProlog
            """;

        internal IReadOnlyList<PdfPostScriptPage> Write(Stream output,IEnumerable<int> pages)
        {
            using var job=new MemoryStream();
            void Line(string text)
            {
                job.Write(Encoding.ASCII.GetBytes(text));
                job.WriteByte(10);
            }
            Line(Header.Replace("\r\n","\n",StringComparison.Ordinal));
            var results=new List<PdfPostScriptPage>();
            int maxWidth=0,maxHeight=0;
            foreach (int number in pages)
            {
                token.ThrowIfCancellationRequested();
                if (results.Count>=250000) throw new InvalidDataException("PostScript page count limit.");
                if (number<1 || number>source.PageCount) throw new ArgumentOutOfRangeException(nameof(pages));
                var (page,bytes)=Prepare(number);
                results.Add(page);
                int pageWidth=checked((int)Math.Ceiling(page.Width)),pageHeight=checked((int)Math.Ceiling(page.Height));
                maxWidth=Math.Max(maxWidth,pageWidth);
                maxHeight=Math.Max(maxHeight,pageHeight);
                string size=FormattableString.Invariant($"{page.Width:0.#########} {page.Height:0.#########}");
                Line(FormattableString.Invariant($"%%Page: {results.Count} {results.Count}"));
                Line(FormattableString.Invariant($"%%PageBoundingBox: 0 0 {pageWidth} {pageHeight}"));
                Line("%%BeginPageSetup");
                Line("<< /PageSize ["+size+"] FSPaper >> setpagedevice");
                Line("%%EndPageSetup");
                Line("gsave");
                Line("FSColour");
                Line("["+size+"] FSPaper aload pop scale");
                Line(FormattableString.Invariant($"<< /ImageType 1 /Width {page.Columns} /Height {page.Rows} /BitsPerComponent 8"));
                Line(FormattableString.Invariant($"   /ImageMatrix [{page.Columns} 0 0 -{page.Rows} 0 {page.Rows}]"));
                Line("   /Interpolate false /Decode [0 1 0 1 0 1]");
                Line("   /DataSource currentfile /ASCII85Decode filter /FlateDecode filter >> image");
                Encode(job,bytes);
                Line("grestore");
                Line("showpage");
                Line("%%PageTrailer");
                if (job.Length>MaxJob) throw new InvalidDataException("PostScript job size limit.");
            }
            if (results.Count==0) throw new ArgumentException("Expected at least one print page.",nameof(pages));
            Line("%%Trailer");
            Line(FormattableString.Invariant($"%%Pages: {results.Count}"));
            Line(FormattableString.Invariant($"%%BoundingBox: 0 0 {maxWidth} {maxHeight}"));
            Line("%%EOF");
            token.ThrowIfCancellationRequested();
            job.WriteTo(output);
            return results.AsReadOnly();
        }

        (PdfPostScriptPage Page,byte[] Bytes) Prepare(int number)
        {
            var (width,height)=source.Size(number,options.Box);
            int dpi=options.Dpi;
            int w=checked((int)Math.Ceiling(width*dpi/72)),h=checked((int)Math.Ceiling(height*dpi/72));
            if (w is <=0 or >65536 || h is <=0 or >65536 || (long)w*h>40000000)
                throw new InvalidDataException("PostScript raster dimensions exceed the print limit.");
            if (options.SimulatePress || options.SpotColors!=null || options.DeviceProfile!=null ||
                options.UseOutputIntent || source.ActiveSeparations(number).Count>0)
            {
                var proof=source.SimulateSeparations(number,new PdfPlateOptions {
                    Dpi=dpi,Box=options.Box,UseOutputIntent=options.UseOutputIntent,DeviceProfile=options.DeviceProfile
                },options.SpotColors,token);
                return (new(number,width,height,proof.Width,proof.Height,true,proof.Limitations),proof.Rgb);
            }
            var scene=source.DisplayPageForUsage(number,"Print",box:options.Box).Scene;
            using var bitmap=new SKBitmap(w,h,SKColorType.Rgba8888,SKAlphaType.Premul);
            if (bitmap.IsNull) throw new InvalidDataException("Could not allocate the print bitmap.");
            using var canvas=new SKCanvas(bitmap);
            canvas.Clear(SKColors.White);
            canvas.Scale((float)(w/(width*PxPerPt)),(float)(h/(height*PxPerPt)));
            var stats=new SkiaStatistics();
            Draw(scene,canvas,stats);
            canvas.Flush();
            if (stats.Pictures!=0 || stats.Markup!=0) throw new InvalidDataException("Incomplete page in print job.");
            var rgb=new byte[3*w*h];
            var pixels=bitmap.GetPixelSpan();
            for (int y=0,k=0;y<h;y++)
            {
                token.ThrowIfCancellationRequested();
                for (int i=y*bitmap.RowBytes,x=0;x<w;x++,i+=4)
                {
                    if (pixels[i+3]!=255) throw new InvalidDataException("Non-opaque print surface.");
                    rgb[k++]=pixels[i];
                    rgb[k++]=pixels[i+1];
                    rgb[k++]=pixels[i+2];
                }
            }
            return (new(number,width,height,w,h,false,Array.Empty<string>()),rgb);
        }

        void Encode(MemoryStream output,byte[] data)
        {
            using var compressed=new MemoryStream();
            using (var z=new ZLibStream(compressed,CompressionLevel.Fastest,true))
                for (int pos=0;pos<data.Length;pos+=65536)
                {
                    token.ThrowIfCancellationRequested();
                    z.Write(data.AsSpan(pos,Math.Min(65536,data.Length-pos)));
                }
            var block=compressed.GetBuffer().AsSpan(0,(int)compressed.Length);
            if (output.Length+block.Length*13L/10+128>MaxJob) throw new InvalidDataException("PostScript job size limit.");
            // Indent encoded data so accidental DSC-like bytes are never
            // interpreted as comments by spoolers that inspect line starts.
            Span<byte> line=stackalloc byte[80];
            line[0]=(byte)' ';
            int column=1;
            for (int pos=0;pos<block.Length;pos+=4)
            {
                if ((pos&65535)==0) token.ThrowIfCancellationRequested();
                int count=Math.Min(4,block.Length-pos);
                uint word=0;
                for (int j=0;j<4;j++) word=(word<<8)|(j<count ? block[pos+j] : 0u);
                for (int j=4;j>=0;j--)
                {
                    line[column+j]=(byte)('!'+word%85);
                    word/=85;
                }
                column+=count+1;
                if (column>=71)
                {
                    line[column++]=10;
                    output.Write(line[..column]);
                    column=1;
                }
            }
            output.Write(line[..column]);
            output.Write("~>\n"u8);
        }
    }
}
