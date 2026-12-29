using System.Security.Cryptography;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One embedded stream. All filenames and name-tree keys are untrusted metadata.</summary>
public sealed record PdfAttachment(int Index, string Name, string Description, string MediaType,
    string Relationship, long? DeclaredSize, int? Page)
{
    public string CreationDate { get; init; } = "";
    public string ModificationDate { get; init; } = "";
    public string? Checksum { get; init; }
    public string FileSystem { get; init; } = "";
    public IReadOnlyDictionary<string, string> FileNames { get; init; } = new Dictionary<string, string>();
    public IReadOnlyList<string> StreamKeys { get; init; } = [];
    public IReadOnlyList<string> TreeNames { get; init; } = [];
    public IReadOnlyList<PdfRelatedFile> RelatedFiles { get; init; } = [];
    public int? RelatedTo { get; init; }
    public PdfEncryptedPayload? EncryptedPayload { get; init; }
    public PdfMacFileInfo? Mac { get; init; }
    internal object? ThumbnailReference { get; init; }
    public bool HasThumbnail => ThumbnailReference != null;
    public bool RequiresRecipient { get; init; }
    /// <summary>Referenced only as a media asset. Metadata inspection
    /// should not trigger decoding or verification of its payload.</summary>
    public bool MediaOnly { get; init; }
}

public sealed record PdfMacFileInfo(string? FileType, string? Creator, bool HasResourceFork);
public sealed record PdfRelatedFile(string Key, string Name, int AttachmentIndex);
public sealed record PdfEncryptedPayload(string Subtype, string Version);
public sealed record PdfAttachmentVerification(bool? SizeMatches, bool? ChecksumMatches);
public sealed record PdfFileAssociation(string Scope, int? Page, int? ObjectNumber, string? Property = null)
{
    public PdfMarkedRange? Range { get; init; }
}

/// <summary>One specification linked through AF or MCAF. AttachmentIndices is empty for external-only data.</summary>
public sealed record PdfAssociatedFile(string Name, string Description, string Relationship, string FileSystem,
    IReadOnlyList<int> AttachmentIndices, IReadOnlyList<PdfFileAssociation> Sources);

public sealed partial class PdfDocument
{
    sealed class FileEntry(Dict spec, string name, string description, string relationship, string fileSystem)
    {
        public readonly Dict Spec = spec;
        public readonly string Name = name, Description = description, Relationship = relationship, FileSystem = fileSystem;
        public readonly List<int> Indices = [];
        public readonly List<string> TreeNames = [];
        public readonly List<PdfFileAssociation> Sources = [];
    }

    sealed class EmbeddedInventory
    {
        public readonly List<PdfAttachment> Attachments = [];
        public readonly List<Dict> Streams = [];
        public readonly HashSet<int> Portable = [];
        public readonly HashSet<Dict> Unavailable = [];
        public readonly List<PdfAssociatedFile> Associated = [];
        public readonly Dictionary<Dict,FileEntry> FromAnnotation = [];
        public readonly List<(byte[] Key, Dict Spec, FileEntry Entry)> Members = [];
        public readonly List<FileEntry> Entries = [];
    }

    EmbeddedInventory? embeddedInventory;
    EmbeddedInventory Inventory
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return embeddedInventory ??= DiscoverFiles();
        }
    }

    public IReadOnlyList<PdfAttachment> Attachments => Inventory.Attachments;
    internal PdfAttachment AttachmentOf(Reference spec) =>
        Attachments[Inventory.Entries.First(e => e.Spec == file.Dictionary(spec)).Indices[0]];
    public IReadOnlyList<PdfAssociatedFile> AssociatedFiles => Inventory.Associated;

    Dict ActiveAttachment(int index)
    {
        var stream = Inventory.Streams[index];
        file.CheckAssetGrant(stream);
        if (file.IgnorePlatformFileData && (!Inventory.Portable.Contains(index) || !file.DataAvailable(stream)))
            throw new NotSupportedException("The selected PDF 2.0 policy excludes this platform-specific file.");
        return stream;
    }

    /// <summary>Returns a copy. No paths in a file specification are ever followed or written.</summary>
    public byte[] ReadAttachment(int index)
    {
        CheckExtraction();
        return file.Decode(ActiveAttachment(index)).ToArray();
    }

    /// <summary>Authorize a locked EFOpen attachment for this read only. The caller
    /// owns the certificate. No grant is applied to other filters or stored for reuse.</summary>
    public byte[] ReadAttachment(int index, System.Security.Cryptography.X509Certificates.X509Certificate2 recipient)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(recipient);
        return file.OpenAttachment(ActiveAttachment(index), recipient);
    }

    /// <summary>Decode a local Mac OS resource fork without following any external file reference.</summary>
    public byte[]? ReadAttachmentResourceFork(int index)
    {
        CheckExtraction();
        file.CheckAssetGrant(Inventory.Streams[index]);
        if (file.IgnorePlatformFileData) return null;
        var parameters = file.Dictionary(Inventory.Streams[index].Get("Params"));
        var mac = file.Dictionary(parameters?.Get("Mac"));
        if (file.Dictionary(mac?.Get("ResFork")) is not { Stream: not null } fork || !file.DataAvailable(fork)) return null;
        file.CheckAssetGrant(fork);
        return file.Decode(fork).ToArray();
    }

    /// <summary>Check the optional Params fields against decoded bytes. MD5 here detects accidental
    /// damage per 7.11.4.1. It provides no authentication or safety guarantee.</summary>
    public PdfAttachmentVerification VerifyAttachment(int index)
    {
        var item = Attachments[index];
        var bytes = file.Decode(ActiveAttachment(index));
        return new(item.DeclaredSize is long size ? size == bytes.LongLength : null,
            item.Checksum is string digest ? Convert.ToHexString(MD5.HashData(bytes)) == digest : null);
    }

    // ISO 32000-1, 7.11 and ISO 32000-2, 14.13. Aliases, related files and association
    // targets refer to the same entry whenever a file specification reuses an EF stream.
    EmbeddedInventory DiscoverFiles()
    {
        var result = new EmbeddedInventory();
        var files = new Dictionary<Dict, FileEntry>();
        var platforms = file.FileKeys(physical: true);
        int budget = 1_000_000;
        void Count()
        {
            if (--budget < 0) throw new InvalidDataException("PDF file specification limit.");
        }

        FileEntry Add(Dict spec, int? page, string fallback = "")
        {
            Count();
            if (files.TryGetValue(spec, out var existing)) return existing;
            if (file.Validating) file.NoteFileSpec(spec, spec.Number);
            var names = new Dictionary<string, string>();
            foreach (var key in platforms)
                if (file.Resolve(spec.Get(key)) is byte[] bytes)
                    names[key] = key == "UF" ? file.Text(bytes) : System.Text.Encoding.Latin1.GetString(bytes);
            var entry = files[spec] = new(spec, names.Values.FirstOrDefault() ?? fallback, file.Text(spec.Get("Desc")),
                file.Name(spec.Get("AFRelationship"), "Unspecified"), file.Name(spec.Get("FS")));
            result.Entries.Add(entry);
            if ((spec.Get("EF") ?? spec.Get("RF") ?? spec.Get("EP")) != null && file.Name(spec.Get("Type")) != "Filespec")
                file.Violation("7.11.3", "filespec-type", "File specification with EF, RF or EP requires Type Filespec.");
            if (file.Validating && file.Resolve(spec.Get("F")) is not byte[] &&
                !platforms.Skip(2).Any(key => file.Resolve(spec.Get(key)) is byte[]))
                file.Violation("7.11.3", "filespec-name", "File specification without a platform-specific name requires F.");
            var rf = file.Dictionary(spec.Get("RF"));
            if (file.Dictionary(spec.Get("EF")) is not { } ef)
            {
                if (rf != null) file.Violation("7.11.3", "filespec-ef", "Related files require an EF dictionary.");
                return entry;
            }
            var streams = new Dictionary<Dict, int>();
            var related = new Dictionary<int, List<PdfRelatedFile>>();
            var keys = new Dictionary<int, List<string>>();
            var payload = file.Dictionary(spec.Get("EP"));
            int Register(Dict stream, string name, int? parent)
            {
                if (streams.TryGetValue(stream, out int seen)) return seen;
                int index = streams[stream] = result.Streams.Count;
                result.Streams.Add(stream);
                var parameters = file.Dictionary(stream.Get("Params"));
                var mac = file.Dictionary(parameters?.Get("Mac"));
                double size = file.Num(parameters?.Get("Size"), -1);
                var checksum = file.Resolve(parameters?.Get("CheckSum")) as byte[];
                if (file.Validating && file.Resolve(parameters?.Get("Size")) != null && (size < 0 || size != Math.Truncate(size)))
                    file.Violation("7.11.4.1", "embedded-size", "Embedded file Size must be a nonnegative integer.");
                if (file.Validating && file.Resolve(parameters?.Get("CheckSum")) != null && checksum is not { Length: 16 })
                    file.Violation("7.11.4.1", "embedded-checksum", "Embedded file CheckSum requires 16 bytes.");
                if (file.Validating && file.Version == "2.0" && file.Resolve(stream.Get("Subtype")) != null)
                {
                    // Approved ISO 32000-2 correction to Table 44. PDF name escapes
                    // have already been expanded by the lexer, including #2F.
                    string mime = file.Name(stream.Get("Subtype"));
                    if (!PdfFile.EmbeddedType(mime,true))
                        file.Violation("7.11.4.1", "embedded-media-type", "Embedded Subtype must be a media type and subtype without parameters.");
                }
                result.Attachments.Add(new(index, name, entry.Description, file.Name(stream.Get("Subtype")), entry.Relationship,
                    size is >= 0 and < 9223372036854775808d && Math.Truncate(size) == size ? (long)size : null, page)
                {
                    FileSystem = entry.FileSystem,
                    RequiresRecipient = stream.OpenEmbedded != null,
                    FileNames = parent == null ? names : new Dictionary<string, string>(),
                    StreamKeys = keys[index] = [],
                    TreeNames = parent == null ? entry.TreeNames : [],
                    RelatedFiles = related[index] = [],
                    RelatedTo = parent,
                    ThumbnailReference = parent == null ? spec.Get("Thumb") : null,
                    CreationDate = file.Text(parameters?.Get("CreationDate")),
                    ModificationDate = file.Text(parameters?.Get("ModDate")),
                    Mac = mac == null ? null : new(PdfFile.MacCode(file.Resolve(mac.Get("Subtype"))),
                        PdfFile.MacCode(file.Resolve(mac.Get("Creator"))),
                        file.Dictionary(mac.Get("ResFork")) is { Stream: not null } fork && file.DataAvailable(fork, physical: true)),
                    Checksum = checksum is { Length: 16 } ? Convert.ToHexString(checksum) : null,
                    EncryptedPayload = payload == null || parent != null ? null :
                        new(file.Name(payload.Get("Subtype")), file.Name(payload.Get("Version")))
                });
                return index;
            }

            // Register all primary streams first. An RF array may include the
            // primary file itself as well as a stream named by a different key.
            foreach (string key in platforms)
            {
                if (file.Resolve(ef.Get(key)) is not { } target) continue;
                if (target is not Dict { Stream: not null } stream)
                {
                    file.Violation("7.11.3", "filespec-stream", "An EF entry must refer to an embedded file stream.");
                    continue;
                }
                if (!file.DataAvailable(stream, physical: true)) { result.Unavailable.Add(stream); continue; }
                int index = Register(stream, key == "F" ? entry.Name : names.GetValueOrDefault(key, entry.Name), null);
                if (keys[index].Count == 0) entry.Indices.Add(index);
                keys[index].Add(key);
                if (file.IgnorePlatformFileData && key is ("F" or "UF")) result.Portable.Add(index);
            }
            if (rf != null)
                foreach (string key in platforms)
                {
                    if (rf.Get(key) == null) continue;
                    var pairs = file.Array(rf.Get(key));
                    if (file.Dictionary(ef.Get(key)) is not { } primary || !streams.TryGetValue(primary, out int parent))
                    {
                        if (ef.Get(key) == null) file.Violation("7.11.4.2", "related-primary", "RF key has no corresponding EF stream.");
                        continue;
                    }
                    if (pairs.Length % 2 != 0)
                        file.Violation("7.11.4.2", "related-pairs", "Related files require name and stream pairs.");
                    for (int i = 0; i + 1 < pairs.Length; i += 2)
                    {
                        Count();
                        if (file.Resolve(pairs[i]) is not byte[] name || file.Dictionary(pairs[i + 1]) is not { Stream: not null } stream)
                        {
                            file.Violation("7.11.4.2", "related-entry", "Invalid related file name or embedded stream.");
                            continue;
                        }
                        if (!file.DataAvailable(stream, physical: true)) { result.Unavailable.Add(stream); continue; }
                        string filename = System.Text.Encoding.Latin1.GetString(name);
                        int index = Register(stream, filename, parent);
                        if (file.IgnorePlatformFileData && key is ("F" or "UF")) result.Portable.Add(index);
                        related[parent].Add(new(key, filename, index));
                    }
                }
            return entry;
        }

        var associatedOwners = new HashSet<Dict>();
        void Link(Dict owner, string scope, int? page = null, object? reference = null, string? property = null,
            PdfMarkedRange? range = null)
        {
            Count();
            var value = file.Resolve(owner.Get(property == null ? "AF" : "MCAF"));
            if (value == null) return;
            associatedOwners.Add(owner);
            if (value is not object?[] specs)
            {
                file.Violation("14.13.1", "associated-array", "Associated files require an array of file specifications.");
                return;
            }
            if (property != null && specs.Length == 0)
                file.Violation("14.13.5", "mcaf-empty", "A marked-content MCAF array must contain a file specification.");
            else if (file.Version=="2.0" && specs.Length==0)
                file.Violation("14.13.1", "associated-empty", "An AF array must contain a file specification.");
            foreach (var item in specs)
            {
                Count();
                if (file.Dictionary(item) is not { Stream: null } spec)
                {
                    file.Violation("14.13.1", "associated-spec", "Associated file entry must be a file specification dictionary.");
                    continue;
                }
                if (file.Name(spec.Get("AFRelationship")).Length == 0)
                    file.Violation("14.13.1", "associated-relationship", "Associated file specification requires AFRelationship.");
                var entry = Add(spec, page);
                if (file.Validating) file.NoteFileSpec(spec, owner.Number, associated: true);
                if (file.Validating && file.Version == "2.0" && entry.Sources.Count == 0 &&
                    entry.Indices.Any(index => result.Attachments[index].MediaType.Length == 0))
                    file.Violation("7.11.4.1", "associated-media-type", "Associated embedded files require a media type in Subtype.");
                // A named property can be unused, or the same key can be
                // invoked several times. Declarations still need validation.
                if (property == null || range != null)
                    entry.Sources.Add(new(scope, page, reference is Reference r ? r.Id : owner.Number, property)
                        { Range = range });
            }
        }

        foreach (var (name, value) in Pairs(file.Dictionary(file.Catalog.Get("Names"))?.Get("EmbeddedFiles"), "Names"))
            if (value is Dict spec && name is byte[] key)
            {
                string decoded = file.Text(key);
                var entry = Add(spec, null, decoded);
                if (file.Validating && file.Dictionary(spec.Get("EF")) == null)
                    file.Violation("7.11.4.1", "embedded-tree-ef", "EmbeddedFiles entries must specify embedded streams via EF.");
                entry.TreeNames.Add(decoded);
                result.Members.Add((key, spec, entry));
            }
            else file.Violation("7.11.4.1", "embedded-tree-item", "Expected an embedded file name and a file specification dictionary.");
        Link(file.Catalog, "Catalog");
        for (int i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            Link(page.Page, "Page", i + 1);
            bool scanProperties = false;
            var visited = new HashSet<Dict>();
            void Graphics(object? raw, int depth)
            {
                Count();
                if (depth > 64) throw new InvalidDataException("PDF attachment resource depth limit.");
                if (file.Dictionary(raw) is not { } d || !visited.Add(d)) return;
                if (d.Stream != null)
                {
                    if (d.Get("AF") != null && AssociationScope(new(d,d.Number,"","Resource",i+1)) is { } scope)
                        Link(d, scope, i + 1, raw);
                    Resources(file.Dictionary(d.Get("Resources")), depth + 1);
                    Graphics(d.Get("SMask"), depth + 1);
                    Graphics(d.Get("Mask"), depth + 1);
                    foreach (var alt in file.Array(d.Get("Alternates")))
                        Graphics(file.Dictionary(alt)?.Get("Image"), depth + 1);
                }
                else foreach (var child in d.Values) Graphics(child, depth + 1);
            }
            void Resources(Dict? resources, int depth)
            {
                if (resources == null || !visited.Add(resources)) return;
                if (file.Dictionary(resources.Get("Properties")) is { } props)
                    foreach (var (key, reference) in props)
                    {
                        Count();
                        if (file.Dictionary(reference) is { } property && property.Get("MCAF") != null)
                        {
                            scanProperties = true;
                            Link(property, "MarkedContentProperty", i + 1, reference, key);
                        }
                    }
                if (depth > 64) throw new InvalidDataException("PDF attachment resources depth limit.");
                void Glyphs(Dict? face)
                {
                    if (face == null || file.Name(face.Get("Subtype")) != "Type3") return;
                    Resources(file.Dictionary(face.Get("Resources")), depth + 1);
                    Graphics(face.Get("CharProcs"), depth + 1);
                }
                if (file.Dictionary(resources.Get("Font")) is { } faces)
                    foreach (var face in faces.Values) { Count(); Glyphs(file.Dictionary(face)); }
                Graphics(resources.Get("XObject"), depth);
                Graphics(resources.Get("Pattern"), depth);
                if (file.Dictionary(resources.Get("ExtGState")) is { } states)
                    foreach (var state in states.Values)
                    {
                        Count();
                        var parameters = file.Dictionary(state);
                        if (file.Dictionary(parameters?.Get("SMask")) is { } mask) Graphics(mask.Get("G"), depth);
                        if (file.Array(parameters?.Get("Font")) is [var face, _]) Glyphs(file.Dictionary(face));
                    }
            }
            foreach (var annot in file.Array(page.Page.Get("Annots")))
                if (file.Dictionary(annot) is { } d)
                {
                    var spec = file.Name(d.Get("Subtype")) == "FileAttachment" ? file.Dictionary(d.Get("FS")) : null;
                    if (file.Validating && file.Name(d.Get("Subtype")) == "FileAttachment" && file.Dictionary(spec?.Get("EF")) == null)
                        file.Violation("7.11.4.1", "attachment-annotation-ef", "FileAttachment annotations require an embedded stream.");
                    if (spec != null) result.FromAnnotation[d] = Add(spec, i + 1);
                    Link(d, "Annotation", i + 1, annot);
                    Graphics(d.Get("AP"), 0);
                    if (file.Name(d.Get("Subtype")) == "Redact") Graphics(d.Get("RO"), 0);
                    if (file.Dictionary(d.Get("MK")) is { } options)
                        foreach (var name in new[] { "I", "RI", "IX" }) Graphics(options.Get(name), 0);
                    if (file.Dictionary(file.Catalog.Get("AcroForm")) is { } acro)
                        Resources(file.Dictionary(acro.Get("DR")), 0);
                }
            Resources(page.Resources, 0);
            if (scanProperties)
            {
                try
                {
                    var scan = ReadProperties(i + 1, file.Diagnostics?.Cancellation ?? default);
                    foreach (var use in scan.Uses)
                        if (use.Location.AssociatedFileCount > 0)
                            Link(use.Properties, "MarkedContentProperty", i + 1, property: use.Location.Name,
                                range: use.Location.Range);
                }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                {
                    if (file.Diagnostics is { } diagnostics) diagnostics.Failure(ex);
                    else file.Warnings.Add("Incomplete marked-content file associations");
                }
            }
        }

        void Visit(object? first, string kind)
        {
            // Association discovery also runs without an exported structure
            // tree. Walk the raw K and DParts edges in order, bounding work
            // across the complete inventory and breaking cycles by identity.
            var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
            var pending = new Stack<(object? Raw,int? Page)>();
            pending.Push((first,null));
            while (pending.TryPop(out var item))
            {
                Count();
                var (raw,page) = item;
                var value = file.Resolve(raw);
                if (value is object?[] children)
                {
                    if (!seen.Add(children)) continue;
                    if (children.Length > budget-pending.Count) throw new InvalidDataException("PDF file specification limit.");
                    for (int i=children.Length-1; i>=0; i--) pending.Push((children[i],page));
                    continue;
                }
                if (value is not Dict d || !seen.Add(d)) continue;
                if (file.Dictionary(d.Get(kind == "DocumentPart" ? "Start" : "Pg")) is { } pageRef &&
                    numbers.TryGetValue(pageRef,out var number)) page = number;
                Link(d,kind,page,raw);
                if (d.Get(kind == "DocumentPart" ? "DParts" : "K") is { } kids)
                    pending.Push((kids,page));
            }
        }
        if (file.Dictionary(file.Catalog.Get("StructTreeRoot")) is { } root)
        {
            Link(root, "StructureTree", reference: file.Catalog.Get("StructTreeRoot"));
            Visit(root.Get("K"), "StructureElement");
        }
        if (file.Dictionary(file.Catalog.Get("DPartRoot")) is { } parts)
            Visit(parts.Get("DPartRootNode"), "DocumentPart");

        var mediaUses = new Dictionary<Dict, int?>();
        foreach (var component in ComponentDictionaries(file.Diagnostics?.Cancellation ?? default))
        {
            var owner = component.Owner;
            // Catch a thumbnail, alternate image or stored appearance outside
            // page resource traversal. Explicit page uses above keep their own
            // provenance, including shared XObjects on several pages.
            if (owner.Get("AF") != null && !associatedOwners.Contains(owner) &&
                AssociationScope(component) is { } scope and not "MarkedContentProperty")
                Link(owner, scope, component.Page);
            if (component.Role == "MarkedContentProperty" && owner.Get("MCAF") != null &&
                !associatedOwners.Contains(owner))
                Link(owner, "MarkedContentProperty",component.Page,property: component.Path);
            foreach (var use in FileUses(component))
            {
                Count();
                if (file.Validating) file.NoteFileUse(use.Role,use.Raw,component.Number,component.Page);
                if (file.Dictionary(use.Raw) is not { Stream: null } spec) continue;
                if (spec.Get("EF") == null) continue;
                if (use.Role is "RichMediaAsset" or "RichMediaInstance" or "ActivationScript" or "SlideResource" or "Movie" or "MediaClip" or "ExternalSound")
                    mediaUses.TryAdd(spec, component.Page);
                else Add(spec, component.Page);
            }
        }
        // Preserve the ordinary attachment view for a specification also
        // referenced from a name tree, annotation, action or AF association.
        int ordinary = result.Attachments.Count;
        foreach (var (spec, page) in mediaUses) Add(spec, page);
        for (int i = ordinary; i < result.Attachments.Count; i++)
            result.Attachments[i] = result.Attachments[i] with { MediaOnly = true };
        foreach (var entry in files.Values)
            if (entry.Sources.Count != 0)
                result.Associated.Add(new(entry.Name, entry.Description, entry.Relationship, entry.FileSystem,
                    entry.Indices, entry.Sources));
        return result;
    }
}
