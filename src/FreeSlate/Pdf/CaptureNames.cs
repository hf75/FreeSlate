using System.Text;

namespace FreeSlate;

/// <summary>One conversion session. Reserve names before emitting any new
/// destination or field. Conflicts with the source document or an earlier
/// reservation fail without changing the open PDF.</summary>
public sealed class PdfCaptureNames
{
    readonly HashSet<string> destinationNames,fieldNames;

    internal PdfCaptureNames(IEnumerable<string> destinations,IEnumerable<string> fields)
    {
        destinationNames=new(destinations,StringComparer.Ordinal);
        fieldNames=new(fields,StringComparer.Ordinal);
    }

    /// <summary>Preserve destination bytes including embedded zeroes.</summary>
    public byte[] Destination(ReadOnlySpan<byte> original,ReadOnlySpan<byte> pageId)
    {
        byte[] name=PdfCaptureIdentity.DestinationName(original,pageId);
        if (!destinationNames.Add(Encoding.Latin1.GetString(name)))
            throw new InvalidOperationException("The generated Web Capture destination is already reserved.");
        return name;
    }

    public string Field(string original,ReadOnlySpan<byte> pageId)
    {
        string name=PdfCaptureIdentity.FieldName(original,pageId);
        if (!fieldNames.Add(name))
            throw new InvalidOperationException("The generated Web Capture field name is already reserved.");
        return name;
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Reserve new names against the current destination and
    /// form-field namespaces before converting a source to PDF pages.</summary>
    public PdfCaptureNames BeginCaptureNames()
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckExtraction();
        return new(destinations.Keys.Select(pair=>pair.Key),Fields.Select(field=>field.Name));
    }
}
