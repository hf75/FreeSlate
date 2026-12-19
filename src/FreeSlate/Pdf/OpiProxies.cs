using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfOpiInk(byte[] Name,double Tint);
public sealed record PdfOpiColor(double Cyan,double Magenta,double Yellow,double Black,byte[] Name);
public sealed record PdfOpiTag(int Number,string[] Values);

/// <summary>OPI attributes. Opaque identifiers and paths are bytes. In 1.3
/// File identifies the source, in 2.0 it identifies the low-resolution image.
/// A dictionary file specification is retained on PdfOpiProxy.</summary>
public sealed record PdfOpiData(string Version)
{
    public byte[]? File { get; init; }
    public double[]? Size { get; init; }
    public double[]? CropRect { get; init; }
    public bool Overprint { get; init; }
    public PdfOpiTag[]? Tags { get; init; }

    // Version 1.3.
    public byte[]? Id { get; init; }
    public string? Comments { get; init; }
    public double[]? CropFixed { get; init; }
    public double[]? Position { get; init; }
    public double[]? Resolution { get; init; }
    public string? ColorType { get; init; }
    public PdfOpiColor? Color { get; init; }
    public double? Tint { get; init; }
    public int[]? ImageType { get; init; }
    public ushort[]? GrayMap { get; init; }
    public bool? Transparency { get; init; }

    // Version 2.0.
    public byte[]? MainImage { get; init; }
    public string? InkMode { get; init; }
    public PdfOpiInk[]? Inks { get; init; }
    public int[]? IncludedImageDimensions { get; init; }
    public int? IncludedImageQuality { get; init; }
}

public sealed record PdfOpiProxy(int ObjectNumber,string Subtype,PdfFileSpecification Specification,PdfOpiData Attributes);

public sealed partial class PdfDocument
{
    /// <summary>Read a proxy by the object number of its image or form.
    /// This also works for nested and shared XObjects. No path is opened.
    /// The returned values include defaults for the selected version.</summary>
    public PdfOpiProxy OpiProxy(int objectNumber,CancellationToken cancellationToken=default)
    {
        CheckExtraction();
        cancellationToken.ThrowIfCancellationRequested();
        if (file.ActiveObject(objectNumber) is not Dict { Stream:not null } owner ||
            file.Resolve(owner.Get("ImageMask")) is true ||
            file.Dictionary(owner.Get("OPI")) is not { } versions)
            throw new InvalidDataException("Expected an OPI proxy object.");
        file.CheckAssetGrant(owner);
        file.RequireOpi(owner,versions,cancellationToken);
        var (version,item)=versions.Single();
        var d=file.Dictionary(item)!;
        long remaining=32_000_000;
        byte[] Bytes(object? raw)
        {
            if (file.Resolve(raw) is not byte[] data || (remaining-=data.Length)<0)
                throw new InvalidDataException("OPI string size limit.");
            return data.ToArray();
        }
        byte[]? Optional(string key)=>file.Resolve(d.Get(key))==null ? null : Bytes(d.Get(key));
        double[]? Numbers(string key)=>file.Resolve(d.Get(key))==null ? null : file.Numbers(d.Get(key));
        int[]? Integers(string key)=>Numbers(key)?.Select(n=>checked((int)n)).ToArray();
        var source=d.Get("F");
        int id=source is Reference r ? r.Id : 0;
        int gen=source is Reference g ? g.Generation : 0;
        PdfFileSpecification spec=file.Dictionary(source) is { } fs ?
            file.FileSpecification(fs,id,gen,ref remaining) :
            new(id,gen,"",Bytes(source),null,"",false,null,null,[],[]);
        var tags=new List<PdfOpiTag>();
        var values=file.Array(d.Get("Tags"));
        for (int i=0;i<values.Length;i+=2)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string Ascii(object? value)=>Encoding.ASCII.GetString(Bytes(value));
            string[] strings=file.Resolve(values[i+1]) is object?[] items ?
                items.Select(Ascii).ToArray() : [Ascii(values[i+1])];
            tags.Add(new((int)file.Num(values[i]),strings));
        }
        var result=new PdfOpiData(version)
        {
            File=spec.FileNameBytes?.ToArray(),
            Size=Numbers("Size"),CropRect=Numbers("CropRect"),
            Overprint=file.Resolve(d.Get("Overprint")) is true,
            Tags=tags.Count>0 ? tags.ToArray() : null
        };
        if (version=="1.3")
        {
            var c=file.Array(d.Get("Color"));
            PdfOpiColor color=c.Length==0 ? new(0,0,0,1,"Black"u8.ToArray()) :
                new(file.Num(c[0]),file.Num(c[1]),file.Num(c[2]),file.Num(c[3]),Bytes(c[4]));
            result=result with
            {
                Id=Optional("ID"),Comments=file.Resolve(d.Get("Comments"))!=null ? file.Text(d.Get("Comments")) : null,
                CropFixed=Numbers("CropFixed") ?? result.CropRect!.ToArray(),
                Position=Numbers("Position"),Resolution=Numbers("Resolution"),
                ColorType=file.Name(d.Get("ColorType"),"Spot"),Color=color,
                Tint=file.Num(d.Get("Tint"),1),ImageType=Integers("ImageType"),
                GrayMap=file.Resolve(d.Get("GrayMap")) is object?[] map ?
                    map.Select(v=>(ushort)file.Num(v)).ToArray() : null,
                Transparency=file.Resolve(d.Get("Transparency")) is not false
            };
        }
        else
        {
            var inks=new List<PdfOpiInk>();
            var array=file.Array(d.Get("Inks"));
            for (int i=1;i<array.Length;i+=2)
            {
                cancellationToken.ThrowIfCancellationRequested();
                inks.Add(new(Bytes(array[i]),file.Num(array[i+1])));
            }
            result=result with
            {
                MainImage=Optional("MainImage"),
                InkMode=array.Length>0 ? "monochrome" : file.Resolve(d.Get("Inks")) as string,
                Inks=inks.Count==0 ? null : inks.ToArray(),
                IncludedImageDimensions=Integers("IncludedImageDimensions"),
                IncludedImageQuality=file.Resolve(d.Get("IncludedImageQuality")) is double n ? (int)n : null
            };
        }
        return new(objectNumber,file.Name(owner.Get("Subtype")),spec,result);
    }
}
