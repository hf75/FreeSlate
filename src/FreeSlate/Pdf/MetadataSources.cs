using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One metadata-bearing resource in the current revision. Path locates the
/// owner from its containing indirect object. A shared stream can have several owners.
/// Page is the first page encountered for a shared component, or null for a global one.</summary>
public sealed record PdfMetadataSource(int Index, string Scope, int? OwnerObject, string Path, int? Page,
    int? StreamObject, bool CanRead);

public sealed partial class PdfDocument
{
    sealed record MetadataOwner(Dict Owner, int? Number, string Path, string Scope, int? Page, Dict? Packet, string Role);
    IReadOnlyList<PdfMetadataSource>? metadataSources;
    List<Dict>? sourceStreams;

    void CheckMetadataGrant(Dict d)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (d.ClearMetadata) return;
        CheckExtraction();
        file.CheckAssetGrant(d);
    }

    /// <summary>Metadata streams for the catalog and its components. Only follows
    /// local PDF references. The search does not decode content or follow URIs.</summary>
    public IReadOnlyList<PdfMetadataSource> MetadataSources
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (metadataSources != null) return metadataSources;
            List<PdfMetadataSource> sources = [];
            List<Dict> streams = [];
            foreach (var owner in MetadataOwners(default))
            {
                if (owner.Packet is not { Stream: not null } d) continue;
                bool canRead = true;
                try { CheckMetadataGrant(d); }
                catch (UnauthorizedAccessException) { canRead = false; }
                sources.Add(new(sources.Count, owner.Scope, owner.Number, owner.Path, owner.Page, d.Number, canRead));
                streams.Add(d);
            }
            sourceStreams = streams;
            return metadataSources = sources.AsReadOnly();
        }
    }

    ReadOnlyMemory<byte> SourcePacket(int index)
    {
        if ((uint)index >= (uint)MetadataSources.Count) throw new ArgumentOutOfRangeException(nameof(index));
        var d = sourceStreams![index];
        CheckMetadataGrant(d);
        return file.Decode(d);
    }

    /// <summary>Decoded packet bytes for a zero-based MetadataSources entry.</summary>
    public byte[] ReadMetadata(int index) => SourcePacket(index).ToArray();

    /// <summary>Read one resource independently. Malformed XML is reported to the caller.</summary>
    public PdfXmpPacket ReadXmp(int index, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        return new XmpReader(null, token).Read(SourcePacket(index));
    }

    IEnumerable<MetadataOwner> MetadataOwners(CancellationToken token, PieceIndex? pieces = null)
    {
        foreach (var component in ComponentDictionaries(token))
        {
            var (owner, number, path, role, page) = component;
            pieces?.Add(owner, page);
            if (owner.Get("Metadata") is { } raw && file.Resolve(raw) is { } value)
            {
                string kind = role switch
                {
                    "Page" or "Catalog" or "Thread" or "MarkedContentProperty" => role,
                    _ => file.Name(owner.Get("Subtype"), file.Name(owner.Get("Type"),
                        owner.Stream == null ? "Dictionary" : "Stream"))
                };
                yield return new(owner, number, path, kind, page, value as Dict, role);
            }
        }
    }

    void CheckMetadataStreams(PdfDiagnostics report, CancellationToken token)
    {
        var seen = new HashSet<Dict>();
        long left = 32 * 1024 * 1024;
        void Inspect(Dict stream, bool document)
        {
            if (!seen.Add(stream)) return;
            report.ObjectNumber = stream.Number;
            if (file.Name(stream.Get("Type")) != "Metadata" || file.Name(stream.Get("Subtype")) != "XML")
                report.Add("14.3.2", "MetadataType", "Expected Type Metadata and Subtype XML.");
            if (seen.Count > 8192 || left <= 0) throw new InvalidDataException("Metadata stream inspection limit.");
            try
            {
                var bytes = file.Decode(stream);
                if ((left -= bytes.Length) < 0) throw new InvalidDataException("Metadata stream inspection limit.");
                if (Version == "2.0")
                {
                    bool utf = !bytes.AsSpan().Contains((byte)0);
                    try { _ = new UTF8Encoding(false, true).GetCharCount(bytes); }
                    catch (DecoderFallbackException) { utf = false; }
                    if (!utf) report.Add("14.3.2", "MetadataEncoding", "PDF 2.0 requires UTF-8 encoded XMP.");
                }
                var graph = new XmpReader(report, token).Read(bytes);
                if (document)
                {
                    documentXmp = graph;
                    metadataProperties = graph.Scalars();
                }
            }
            catch (XmlException ex)
            {
                // Never include XML text, entities or external identifiers in diagnostics.
                string location = ex.LineNumber > 0 ? $" Line {ex.LineNumber}, column {ex.LinePosition}." : "";
                report.Add("14.3.2", "MetadataXml", "Metadata XML is malformed or contains a prohibited DTD." + location);
                if (document)
                {
                    // This packet has already failed the XML check. Record the fallback
                    // here so title lookup neither parses it a second time nor attributes
                    // the same syntax failure to a reader limit. Decode and budget
                    // failures below still follow the normal processing-failure path.
                    metadataProperties = [];
                    report.Add("14.3.2", "ReaderWarning", "Unreadable XMP metadata", "Warning");
                }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
        }
        var pieces = new PieceIndex(file, report);
        foreach (var owner in MetadataOwners(token, pieces))
        {
            report.Page = owner.Page;
            report.ObjectNumber = owner.Number;
            if (owner.Packet is not { Stream: not null } stream || owner.Owner.Get("Metadata") is not Reference)
                report.Add("14.3.2", "MetadataStream", "Metadata requires an indirect stream.");
            else
            {
                // A dictionary can describe a resource of its own. The
                // intended subject of the packet is not machine-verifiable.
                // Keep the original owner and point out closer locations.
                var d = owner.Owner;
                string? alternative = owner.Role == "Resources" ? "the individual resource" :
                    owner.Role == "Resource" && file.Resolve(d.Get("PatternType")) is 2.0 &&
                        file.Dictionary(d.Get("Shading")) != null ? "the shading dictionary" :
                    owner.Role == "Resource" && file.Name(d.Get("Type")) == "Font" &&
                        file.Dictionary(d.Get("FontDescriptor")) is { } desc &&
                        (file.Dictionary(desc.Get("FontFile")) ?? file.Dictionary(desc.Get("FontFile2")) ??
                         file.Dictionary(desc.Get("FontFile3"))) is { Stream:not null } ? "the font file stream" :
                    null;
                if (alternative != null)
                    report.Advise("MetadataPlacement",$"For metadata describing the underlying data, prefer {alternative}.",
                        owner.Number,"14.3.2");
                Inspect(stream, owner.Owner == file.Catalog);
            }
        }
        report.Page = null;
        foreach (var d in file.IndexedPieceOwners()) pieces.Add(d, null);
        foreach (var item in file.IndexedMetadata())
        {
            token.ThrowIfCancellationRequested();
            if (item.Stream == null)
            {
                report.ObjectNumber = item.Number;
                report.Add("14.3.2", "MetadataStream", "A metadata object must be a stream.");
            }
            else Inspect(item, false);
        }
        report.ObjectNumber = file.Catalog.Number;
    }
}
