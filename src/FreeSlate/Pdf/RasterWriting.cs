using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Lossy JPEG settings for a scan. Quality is 1 through 100.
/// Even at 100 the transform may round values. A null transform selects
/// conversion for RGB and no conversion for the other component layouts.</summary>
public sealed record PdfDctOptions(int Quality=85,int? ColorTransform=null,
    bool Progressive=false,int RestartInterval=0);

/// <summary>Uncompressed top-down rows. Pack DeviceGray, DeviceRGB or
/// DeviceCMYK components consecutively, most significant bit first, and
/// start each row on a byte boundary. CyanMagenta selects two DeviceN inks.
/// Dpi applies to both dimensions. JPEG, reversible JPEG 2000 and
/// lossless chains are alternatives. Omitting all selects Flate. IccProfile
/// describes the supplied samples or the alternate of a DeviceN colour space.</summary>
public sealed record PdfRasterPage(int Columns,int Rows,byte[] Samples,
    string ColorSpace="DeviceGray",int BitsPerComponent=8,double Dpi=300,
    IReadOnlyList<PdfLosslessFilter>? Filters=null,PdfDctOptions? Jpeg=null,byte[]? IccProfile=null,
    bool Jpeg2000=false)
{
    /// <summary>Required with ColorSpace set to DeviceN and Jpeg2000 enabled.
    /// The order of Colorants is the order of the packed input samples.</summary>
    public PdfJpxVendorColor? JpxVendor { get; init; }

    // A sanitised page can have a fractional original size on either axis.
    // The sample grid is rounded up independently when rendering the crop.
    internal (double Width,double Height)? PagePoints { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Create one PDF image XObject per supplied page. The caller
    /// keeps the destination. Pages are validated and serialized before
    /// writing the first byte to an empty stream.</summary>
    public static void WriteRasterPages(Stream destination,IEnumerable<PdfRasterPage> pages,
        string version="1.7",CancellationToken cancellationToken=default)
        => WriteRasterPages(destination,pages,false,version,cancellationToken);

    /// <summary>Optionally group ordinary objects in compressed streams and
    /// write the page index as a cross-reference stream.</summary>
    public static void WriteRasterPages(Stream destination,IEnumerable<PdfRasterPage> pages,
        bool compressObjects,string version="1.7",CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(pages);
        if (!destination.CanWrite || destination.CanSeek && (destination.Length!=0 || destination.Position!=0))
            throw new ArgumentException("Expected an empty, writable PDF output.",nameof(destination));
        if (version is not ("1.7" or "2.0")) throw new ArgumentOutOfRangeException(nameof(version));
        cancellationToken.ThrowIfCancellationRequested();

        var objects=new ObjectPlan(1);
        var directory=new Dict { ["Type"]="Pages" };
        var tree=objects.Add(directory);
        var root=objects.Add(new Dict { ["Type"]="Catalog",["Pages"]=tree });
        var kids=new List<object>();
        long budget=PdfFile.Limit,renderedBudget=2L*1024*1024*1024;
        foreach (var page in pages)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(page);
            ArgumentNullException.ThrowIfNull(page.Samples);
            if (kids.Count>=8191 || (page.PagePoints==null ? (budget-=page.Samples.Length) : (renderedBudget-=page.Samples.Length))<0)
                throw new InvalidDataException("PDF raster input size limit.");
            int w=page.Columns,h=page.Rows,bits=page.BitsPerComponent;
            var vendor=VendorColor(page,ref budget,cancellationToken);
            int channels=page.ColorSpace switch
            {
                "DeviceGray"=>1,"CyanMagenta"=>2,"DeviceRGB"=>3,"DeviceCMYK"=>4,
                "DeviceN" when vendor!=null=>vendor.Colorants.Length,
                _=>throw new ArgumentException("Unsupported scan colour space.")
            };
            if (w is <1 or >100000 || h is <1 or >100000 || (long)w*h>40000000 ||
                bits is not (1 or 2 or 4 or 8 or 16) || (long)((w*channels*bits+7)/8)*h!=page.Samples.Length)
                throw new InvalidDataException("Expected complete PDF scan rows.");
            var (width,height)=page.PagePoints ?? (w*72.0/page.Dpi,h*72.0/page.Dpi);
            if (!double.IsFinite(width+height) || !double.IsFinite(page.Dpi) || page.Dpi<=0 || Math.Min(width,height)<0.000001 ||
                Math.Max(width,height)>14400)
                throw new ArgumentOutOfRangeException(nameof(page.Dpi));
            string alternate=vendor?.AlternateColorSpace ?? (channels==2 ? "DeviceCMYK" : page.ColorSpace);
            object space=alternate;
            if (page.IccProfile is { } profile)
            {
                if ((budget-=profile.Length)<0) throw new InvalidDataException("PDF raster input size limit.");
                var icc=new PdfColorProfile(profile);
                string expected=alternate switch { "DeviceGray"=>"GRAY","DeviceRGB"=>"RGB",_=>"CMYK" };
                if (icc.ColorSpace!=expected || profile[10]!=0 || profile[11]!=0 ||
                    System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(profile)!=profile.Length)
                    throw new InvalidDataException("Scan colour space or length disagrees with the supplied ICC profile.");
                IccProfile.CheckDirectory(profile, (_,message) => throw new InvalidDataException(message), cancellationToken);
                icc.Get("RelativeColorimetric",false,false);
                var stream=objects.Add(new Dict { ["N"]=icc.Components,["Alternate"]=space,
                    Stream=profile.ToArray() });
                space=new object[] { "ICCBased",stream };
            }
            if (vendor!=null) space=VendorInks(objects,vendor,space);
            else if (channels==2) space=TwoInks(objects,space);
            var image=new Dict
            {
                ["Type"]="XObject",["Subtype"]="Image",["ColorSpace"]=space,
                ["Width"]=w,["Height"]=h,["BitsPerComponent"]=bits
            };
            if (page.Jpeg2000)
            {
                if (page.Jpeg!=null || page.Filters!=null)
                    throw new ArgumentException("Select only one scan compression method.");
                image.Remove("BitsPerComponent");
                image["Filter"]="JPXDecode";
                image.Stream=Jpx.Encode(page,channels,cancellationToken,vendor);
                image["Metadata"]=objects.Add(new Dict { ["Type"]="Metadata",["Subtype"]="XML",
                    Stream=ScanMetadata(page) });
            }
            else if (page.Jpeg is { } jpeg)
            {
                if (bits!=8 || page.Filters!=null || channels==2 && version=="2.0")
                    throw new ArgumentException("Invalid DCT scan depth, filter combination or component count.");
                image["Filter"]="DCTDecode";
                if (jpeg.ColorTransform is int transform)
                    image["DecodeParms"]=new Dict { ["ColorTransform"]=transform };
                image.Stream=new Dct.Encoder(w,h,channels,page.Samples,jpeg,cancellationToken).Encode();
            }
            else
            {
                var stages=FilterWriter.Snapshot(page.Filters ?? [new("FlateDecode")]);
                for (int i=0;i<stages.Length;i++)
                {
                    var stage=stages[i];
                    if (stage.Name is not ("CCITTFaxDecode" or "JBIG2Decode")) continue;
                    if (i!=stages.Length-1 || channels!=1 || bits!=1 ||
                        (stage.Fax?.Columns ?? stage.Jbig2?.Columns ?? w)!=w)
                        throw new ArgumentException("The terminal bitonal filter must match the scan grid.");
                    stages[i]=stage.Name=="CCITTFaxDecode" ?
                        stage with { Fax=stage.Fax ?? new(w) } : stage with { Jbig2=stage.Jbig2 ?? new(w) };
                }
                image.Stream=FilterWriter.Encode(page.Samples,stages,cancellationToken);
                FilterWriter.Describe(image,stages);
            }
            if (page.PagePoints!=null && (budget-=image.Stream.Length)<0)
                throw new InvalidDataException("PDF raster output size limit.");
            var xobjects=new Dict { ["Scan"]=objects.Add(image) };
            var resources=new Dict { ["XObject"]=xobjects };
            // 14.2. Only graphics state, matrix and a single image are used.
            if (version=="1.7") resources["ProcSet"]=new object[] { "PDF",channels==1 ? "ImageB" : "ImageC" };
            string program=FormattableString.Invariant($"q {width:0.########} 0 0 {height:0.########} 0 0 cm /Scan Do Q\n");
            var content=objects.Add(new Dict { Stream=Encoding.ASCII.GetBytes(program) });
            kids.Add(objects.Add(new Dict
            {
                ["Type"]="Page",["Parent"]=tree,["MediaBox"]=new object[] { 0,0,width,height },
                ["Resources"]=resources,["Contents"]=content
            }));
        }
        if (kids.Count==0) throw new ArgumentException("A scan requires at least one page.",nameof(pages));
        directory["Count"]=kids.Count;
        directory["Kids"]=kids.ToArray();
        var packed=compressObjects ? new ObjectStreamWriter(objects,cancellationToken) : null;
        WriteStandalone(destination,objects,root,version,packed,cancellationToken);
    }

    static byte[] ScanMetadata(PdfRasterPage page)
    {
        const string tiff="http://ns.adobe.com/tiff/1.0/";
        var metadata=new XmpUpdate(null);
        string Scalar(long n) => n.ToString(CultureInfo.InvariantCulture);
        metadata.Simple(tiff,"ImageWidth",Scalar(page.Columns));
        metadata.Simple(tiff,"ImageLength",Scalar(page.Rows));
        metadata.Simple(tiff,"ResolutionUnit","2");
        long divisor=1000000,numerator=checked((long)Math.Round(page.Dpi*divisor));
        while (divisor>1 && numerator%10==0)
        {
            numerator/=10;
            divisor/=10;
        }
        string ratio=Scalar(numerator)+"/"+Scalar(divisor);
        metadata.Simple(tiff,"XResolution",ratio);
        metadata.Simple(tiff,"YResolution",ratio);
        return metadata.Serialize();
    }

    static object[] TwoInks(ObjectPlan plan,object alternate)
    {
        var tint=plan.Add(new Dict
        {
            ["FunctionType"]=4,["Domain"]=new object[] { 0,1,0,1 },
            ["Range"]=new object[] { 0,1,0,1,0,1,0,1 }, Stream="{ 0 0 }"u8.ToArray()
        });
        return ["DeviceN",new object[] { "Cyan","Magenta" },alternate,tint];
    }
}
