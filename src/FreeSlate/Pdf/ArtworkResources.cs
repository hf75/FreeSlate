using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A 3D stream's named resource. Local indicates the availability of
/// stream bytes. The namespace also permits non-stream PDF objects.</summary>
public sealed record PdfArtworkResource(string Name,string Type,string Subtype,int? ObjectNumber,bool Local)
{
    internal Dict? Source { get; init; }
}

public sealed partial class PdfDocument
{
    PdfArtworkResource DescribeArtworkResource(string name,object? value)
    {
        if (value is not Dict entry)
            return new(name,value switch
            {
                object?[]=>"Array",string=>"Name",byte[]=>"String",double=>"Number",bool=>"Boolean",_=>"Null"
            },"",null,false);
        var type=file.Name(entry.Get("Type"),entry.Stream==null?"Dictionary":"Stream");
        var source=type=="Filespec" ? LocalMediaFile(entry) :
            entry.Stream!=null && file.DataAvailable(entry) ? entry : null;
        return new(name,type,file.Name(source?.Get("Subtype"),file.Name(entry.Get("Subtype"))),
            entry.Number,source!=null) { Source=source };
    }

    /// <summary>Copy a local stream by exact text key from the 3D Resources
    /// name tree. An external name or path never triggers a file lookup.
    /// The Resources entry is deprecated in PDF 2.0.</summary>
    public byte[] ReadArtworkResource(int mediaIndex,string name)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(name);
        if (Media[mediaIndex].Type!="3D") throw new ArgumentException("Expected 3D.",nameof(mediaIndex));
        var art=Artwork(mediaIndex);
        CheckMediaGrant(art.Stream!);
        PdfArtworkResource? match=null;
        foreach (var resource in art.Resources)
            if (resource.Name==name)
            {
                if (match!=null) throw new InvalidDataException("Ambiguous 3D resource text key.");
                match=resource;
            }
        if (match==null) throw new KeyNotFoundException("Missing 3D resource.");
        if (match.Source is not { } stream) throw new NotSupportedException("No local 3D resource stream.");
        CheckMediaGrant(stream);
        return DecodeMedia(stream).ToArray();
    }
}
