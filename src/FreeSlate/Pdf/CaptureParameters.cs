using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Resolved converter settings. A missing dictionary selects
/// the defaults supplied by the caller. Names are strings and PDF string
/// values retain their original bytes.</summary>
public sealed record PdfCaptureParameters(bool UsesDefaults,IReadOnlyDictionary<string,object?> Values);

/// <summary>Detached settings stream with its encoded local bytes.</summary>
public sealed record PdfCaptureParameterStream(IReadOnlyDictionary<string,object?> Dictionary,byte[] Bytes);

public sealed partial class PdfDocument
{
    /// <summary>Retrieve global settings or those for one exact converter
    /// name. No code, external stream or resource is run or opened. The
    /// settings may contain sensitive fields omitted from normal inspection.</summary>
    public PdfCaptureParameters CaptureParameters(PdfCaptureCommand command,string? converter=null,
        IReadOnlyDictionary<string,object?>? defaults=null)
    {
        var settings=file.Dictionary(CaptureRecord(command).Get("S"));
        if (converter!=null && !CaptureConverterKey(converter,out _))
            throw new ArgumentException("Expected a complete converter name.",nameof(converter));
        object? requested=converter==null ? settings?.Get("G") : file.Dictionary(settings?.Get("C"))?.Get(converter);
        if (file.Resolve(requested)==null)
            return new(true,defaults ?? new Dictionary<string,object?>().AsReadOnly());
        if (file.Dictionary(requested) is not { Stream:null } selected)
            throw new InvalidDataException("Invalid Web Capture settings dictionary.");

        int budget=200_000;
        long bytes=32_000_000;
        var active=new HashSet<object>(ReferenceEqualityComparer.Instance);
        byte[] Copy(byte[] value)
        {
            if ((bytes-=value.Length)<0) throw new InvalidDataException("Capture settings size limit.");
            return (byte[])value.Clone();
        }
        object? Read(object? raw,int depth)
        {
            if (--budget<0 || depth>48) throw new InvalidDataException("Capture settings expansion limit.");
            var value=file.Resolve(raw);
            if (value is byte[] data) return Copy(data);
            if (value is null or bool or string or double) return value;
            if (!active.Add(value)) throw new InvalidDataException("Cyclic Web Capture converter settings.");
            try
            {
                if (value is object?[] items) return items.Select(i=>Read(i,depth+1)).ToArray();
                if (value is Dict d)
                {
                    var fields=new Dictionary<string,object?>(StringComparer.Ordinal);
                    foreach (var (key,item) in d)
                    {
                        if ((bytes-=key.Length)<0) throw new InvalidDataException("Capture settings size limit.");
                        fields.Add(key,Read(item,depth+1));
                    }
                    if (d.Stream==null) return fields.AsReadOnly();
                    if (file.Resolve(d.Get("F"))!=null) throw new InvalidDataException("External capture settings stream.");
                    return new PdfCaptureParameterStream(fields.AsReadOnly(),Copy(d.Stream));
                }
                throw new InvalidDataException("Unsupported Web Capture parameter.");
            }
            finally { active.Remove(value); }
        }
        return new(false,(IReadOnlyDictionary<string,object?>)Read(selected,0)!);
    }
}
