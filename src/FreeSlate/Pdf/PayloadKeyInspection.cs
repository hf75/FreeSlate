using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Provenance of an exact public name-tree key, supplied by a
/// producer or archive that knows how the alias was chosen.</summary>
public enum PdfPayloadKeyOrigin { Unknown, Independent, Derived }

/// <summary>Disjoint key counts for Table 32. A suspected copy is a
/// conservative spelling match. An unfamiliar spelling alone never proves
/// independence. The report includes neither the original nor public keys.</summary>
public sealed record PdfPayloadKeyReport(int Inspected, int Derived, int SuspectedCopies, int Independent,
    int Unknown, int WithoutSourceName)
{
    public bool AllAccountedFor => Inspected>0 && Derived==0 && SuspectedCopies==0 && Unknown==0;
}

public sealed partial class PdfDocument
{
    /// <summary>Inspect all EmbeddedFiles keys of an encrypted payload
    /// wrapper, including companions. Only the active revision is inspected.
    /// No payload is opened. The optional lookup receives a separate copy of
    /// each key's exact PDF string bytes. Supply evidence for this wrapper
    /// only. A matching source spelling takes precedence over a positive
    /// assertion. This check is independent of structural validation.</summary>
    public PdfPayloadKeyReport InspectEncryptedPayloadNames(PdfPayloadSourceName source,
        Func<ReadOnlyMemory<byte>,PdfPayloadKeyOrigin>? lookup=null,
        CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        CheckExtraction();
        var catalog=file.Catalog;
        if (Version!="2.0" || file.Dictionary(catalog.Get("Collection")) is not { } collection ||
            file.Resolve(collection.Get("D")) is not byte[] primary ||
            file.Dictionary(catalog.Get("Names"))?.Get("EmbeddedFiles") is not { } root)
            throw new InvalidDataException("Expected a PDF 2.0 encrypted payload wrapper.");

        var keys=new List<byte[]>();
        long budget=8<<20;
        bool found=false;
        file.CheckEmbeddedKeys(root,(key,value)=>
        {
            if (file.Dictionary(value) is not { Stream:null } spec)
                throw new InvalidDataException("Invalid embedded file specification.");
            if (key.Length>65536 || (budget-=1L+key.Length)<0 || keys.Count>=65536)
                throw new InvalidDataException("Payload name inspection limit.");
            if (key.AsSpan().SequenceEqual(primary) && file.Name(spec.Get("AFRelationship"))=="EncryptedPayload" &&
                file.Dictionary(spec.Get("EP"))!=null) found=true;
            keys.Add(key);
        },cancellationToken);
        if (!found) throw new InvalidDataException("Missing encrypted payload key.");
        if (source.Original==null) return new(keys.Count,0,0,0,0,keys.Count);
        var names=new PayloadNames(Stream.Null,source);
        int derived=0, suspected=0, independent=0, unknown=0;
        foreach (var key in keys)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var origin=lookup==null ? PdfPayloadKeyOrigin.Unknown : lookup(key.AsSpan().ToArray());
            cancellationToken.ThrowIfCancellationRequested();
            if (!Enum.IsDefined(origin)) throw new ArgumentOutOfRangeException(nameof(lookup));
            if (origin==PdfPayloadKeyOrigin.Derived) derived++;
            else if (names.RepeatsSource(file.Text(key))) suspected++;
            else if (origin==PdfPayloadKeyOrigin.Independent) independent++;
            else unknown++;
        }
        return new(keys.Count,derived,suspected,independent,unknown,0);
    }
}
