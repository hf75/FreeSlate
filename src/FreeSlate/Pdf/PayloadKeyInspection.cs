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
        var (keys,_)=PayloadDirectory(cancellationToken,checkAssociation:false);
        if (source.Original==null) return new(keys.Count,0,0,0,0,keys.Count);
        var names=new PayloadNames(Stream.Null,source);
        int derived=0, suspected=0, independent=0, unknown=0;
        foreach (var key in keys)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var origin=lookup==null ? PdfPayloadKeyOrigin.Unknown : lookup(key.AsSpan().ToArray());
            cancellationToken.ThrowIfCancellationRequested();
            if (!Enum.IsDefined(origin)) throw new ArgumentOutOfRangeException(nameof(lookup));
            var text=file.Text(key);
            if (origin==PdfPayloadKeyOrigin.Derived) derived++;
            else if (names.ContainsOriginal(key,text) || names.LooksDerived(key,text)) suspected++;
            else if (origin==PdfPayloadKeyOrigin.Independent) independent++;
            else unknown++;
        }
        return new(keys.Count,derived,suspected,independent,unknown,0);
    }

    // Collect and check the whole ordered directory before consulting any
    // external evidence. Never decode the embedded document to inspect names.
    (List<byte[]> Keys,Dict Payload) PayloadDirectory(CancellationToken cancellationToken,bool checkAssociation)
    {
        cancellationToken.ThrowIfCancellationRequested();
        CheckExtraction();
        var catalog=file.Catalog;
        if (Version!="2.0" || file.IsEncrypted || file.RebuiltIndex ||
            file.Dictionary(catalog.Get("Collection")) is not { Stream:null } collection ||
            file.Resolve(collection.Get("D")) is not byte[] primary ||
            file.Dictionary(catalog.Get("Names")) is not { Stream:null } names ||
            names.Get("EmbeddedFiles") is not { } root)
            throw new InvalidDataException("Expected a PDF 2.0 encrypted payload wrapper.");

        var keys=new List<byte[]>();
        long budget=8<<20;
        Dict? selected=null, payload=null;
        file.CheckEmbeddedKeys(root,(key,value)=>
        {
            if (file.Dictionary(value) is not { Stream:null } spec)
                throw new InvalidDataException("Invalid embedded file specification.");
            if (key.Length>65536 || (budget-=1L+key.Length)<0 || keys.Count>=65536)
                throw new InvalidDataException("Payload name inspection limit.");
            if (key.AsSpan().SequenceEqual(primary)) selected=spec;
            if (checkAssociation)
            {
                if (spec.Number==null || file.Name(spec.Get("Type"))!="Filespec" ||
                    file.Dictionary(spec.Get("EF")) is not { Stream:null } streams ||
                    !Embedded("F") && !Embedded("UF"))
                    throw new InvalidDataException("Expected an embedded file specification.");
                bool Embedded(string key) => file.Resolve(spec.Get(key)) is byte[] &&
                    file.Dictionary(streams.Get(key)) is { Stream:not null };
                if (file.Resolve(spec.Get("EP"))!=null || file.Name(spec.Get("AFRelationship"))=="EncryptedPayload")
                {
                    if (payload!=null && payload!=spec)
                        throw new InvalidDataException("Ambiguous encrypted payload source.");
                    payload=spec;
                }
            }
            keys.Add(key);
        },cancellationToken);
        if (selected==null || file.Name(selected.Get("AFRelationship"))!="EncryptedPayload" ||
            file.Dictionary(selected.Get("EP")) is not { Stream:null } ep)
            throw new InvalidDataException("Missing encrypted payload key.");
        if (checkAssociation)
        {
            var associated=file.Array(catalog.Get("AF"));
            if (associated.Length>65536) throw new InvalidDataException("Payload association limit.");
            bool linked=false;
            foreach (var item in associated)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item is Reference && file.Dictionary(item)==selected) { linked=true; break; }
            }
            if (!linked || selected!=payload || file.Name(collection.Get("View"))!="H" ||
                file.Resolve(ep.Get("Type")) is not (null or "EncryptedPayload") ||
                file.Resolve(ep.Get("Subtype")) is not string { Length:>0 } ||
                file.Resolve(ep.Get("Version")) is not (null or string))
                throw new InvalidDataException("Invalid encrypted payload association.");
        }
        return (keys,selected);
    }
}
