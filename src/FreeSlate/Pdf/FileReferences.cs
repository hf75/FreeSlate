using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A use in a known file-specification position. Object zero in the
    /// specification denotes a direct value. Path starts at the containing indirect
    /// owner, with each array index and dictionary key represented as a separate step.</summary>
    public sealed record PdfFileReference(string Role, int? Page, int? OwnerObject, int? OwnerGeneration,
        string Path, bool Simple, PdfFileSpecification Specification);

    /// <summary>File references and typed dictionaries effective at the end of one save.
    /// The indexed set also includes disconnected indirect dictionaries.</summary>
    public sealed record PdfFileSnapshot(int Revision, IReadOnlyList<PdfFileReference> References,
        IReadOnlyList<PdfFileSpecification> Indexed);

    public sealed partial class PdfDocument
    {
        sealed record FileUse(Component Owner, string Role, string Key, object Raw);

        // Key names alone are ambiguous. /F is a flag or a field formatter in
        // some dictionaries and a file specification in others. Follow only
        // defined roles. Opaque extension dictionaries remain opaque.
        string? AssociationScope(Component component)
        {
            var owner = component.Owner;
            if (owner.Stream != null)
            {
                string type = file.Name(owner.Get("Type"));
                if (type == "Metadata") return type;
                string subtype = file.Name(owner.Get("Subtype"));
                if (type == "XObject" || subtype is "Form" or "Image" or "PS") return subtype.Length == 0 ? "XObject" : subtype;
                return null;
            }
            return component.Role switch
            {
                "Catalog" or "Page" or "Annotation" or "DocumentPart" or "MarkedContentProperty" => component.Role,
                "Structure" => "StructureTree",
                "StructureElement" when file.Name(owner.Get("Type")) is not ("MCR" or "OBJR") => "StructureElement",
                _ => file.Name(owner.Get("Type")) switch
                {
                    "DPart" => "DocumentPart", "Annot" => "Annotation", "StructElem" => "StructureElement",
                    "StructTreeRoot" => "StructureTree", _ => null
                }
            };
        }

        IEnumerable<FileUse> FileUses(Component location)
        {
            var owner = location.Owner;
            var context = location.Role;
            string? type = owner.Get("Type") as string;
            if (owner.Get("Type") is Reference) type = file.Name(owner.Get("Type"));
            if (owner.Get("F") is { } raw)
            {
                string? role = (context, type) switch
                {
                    _ when owner.Stream != null => type == "Sound" || context == "Sound" ? "ExternalSound" : "ExternalStream",
                    ("Movie", _) => "Movie",
                    ("Reference", _) => "ReferenceXObject",
                    ("OPIProxy", _) => "OPI",
                    ("Action", _) or (_, "Action") when file.Name(owner.Get("S")) is
                        "Launch" or "GoToR" or "GoToE" or "Thread" or "SubmitForm" or "ImportData" =>
                            file.Name(owner.Get("S")),
                    _ => null
                };
                if (role != null) yield return new(location, role, "F", raw);
            }
            if (owner.Get("FS") is { } annotation && (context == "Annotation" || type == "Annot") &&
                file.Name(owner.Get("Subtype")) == "FileAttachment")
                yield return new(location, "FileAttachment", "FS", annotation);
            if (owner.Get("D") is { } data && (context == "MediaClip" || type == "MediaClip") &&
                file.Name(owner.Get("S")) == "MCD" && file.Dictionary(data) is not { Stream: not null })
                yield return new(location, "MediaClip", "D", data);
            if (owner.Get("Schema") is { } schema && (context == "Namespace" || type == "Namespace"))
                yield return new(location, "Namespace", "Schema", schema);
            if (owner.Get("Asset") is { } asset && (context == "Instance" || type == "RichMediaInstance"))
                yield return new(location, "RichMediaInstance", "Asset", asset);
            if (context is "FileTree" or "AssetTree" or "SlideResources")
            {
                var names = file.Array(owner.Get("Names"));
                string role = context switch
                {
                    "FileTree" => "EmbeddedFiles", "AssetTree" => "RichMediaAsset", _ => "SlideResource"
                };
                for (int i=1;i<names.Length;i+=2)
                {
                    if (names[i] is not { } value) continue;
                    // The slide-show directory may also contain images and
                    // implementation-defined resources with their own type.
                    if (context=="SlideResources" &&
                        file.Name(file.Dictionary(value)?.Get("Type"))!="Filespec") continue;
                    yield return new(location,role,FormattableString.Invariant($"Names/{i}"),value);
                }
            }
            // These arrays are not interchangeable. Profile entries can
            // describe an embedded file or an external URL. The other
            // two arrays require indirect dictionary references.
            (string? list,string? use) = (context,type) switch
            {
                ("Structure",_) or (_,"StructTreeRoot") => ("PronunciationLexicon","PronunciationLexicon"),
                ("ProfileReference",_) => ("URLs","OutputProfile"),
                ("RichActivation",_) or (_,"RichMediaActivation") => ("Scripts","ActivationScript"),
                _ => (null,null)
            };
            if (list!=null && owner.Get(list)!=null)
            {
                var objects=file.Array(owner.Get(list));
                for (int i=0;i<objects.Length;i++)
                    if (objects[i] is { } value)
                        yield return new(location,use!,FormattableString.Invariant($"{list}/{i}"),value);
            }
            string key = context == "MarkedContentProperty" ? "MCAF" : "AF";
            if (owner.Get(key) != null && AssociationScope(location) != null)
            {
                var associations = file.Array(owner.Get(key));
                for (int i = 0; i < associations.Length; i++)
                    if (associations[i] is { } item)
                        yield return new(location, key, FormattableString.Invariant($"{key}/{i}"), item);
            }
        }

        public IEnumerable<PdfFileReference> EnumerateFileReferences(CancellationToken cancellationToken = default)
        {
            CheckExtraction();
            long budget = PdfFile.Limit;
            int count = 0;
            foreach (var owner in ComponentDictionaries(cancellationToken))
                foreach (var use in FileUses(owner))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    ObjectDisposedException.ThrowIf(disposed, this);
                    if (++count > 250000 || (budget -= owner.Path.Length + use.Key.Length) < 0)
                        throw new InvalidDataException("PDF file reference limit.");
                    var resolved = file.Resolve(use.Raw);
                    int id = use.Raw is Reference r ? r.Id : 0;
                    int generation = use.Raw is Reference g ? g.Generation : 0;
                    PdfFileSpecification specification;
                    if (resolved is byte[] bytes)
                    {
                        if ((budget -= bytes.Length) < 0) throw new InvalidDataException("PDF file reference limit.");
                        specification = new(id, generation, "", bytes.ToArray(), null, "", false, null, null, [], []);
                    }
                    else if (resolved is Dict { Stream: null } spec)
                        specification = file.FileSpecification(spec, id, generation, ref budget);
                    else continue;
                    yield return new(use.Role, owner.Page, owner.Number, file.GenerationOf(owner.Number),
                        owner.Path + "/" + use.Key, resolved is byte[], specification);
                }
        }

        /// <summary>Inspect recognized file references in chronological order. Each
        /// prefix is opened with its own trailer, index, security and access checks.
        /// Unavailable history is reported rather than silently using the current save.</summary>
        public IEnumerable<PdfFileSnapshot> FileReferenceHistory(string? password = null,
            X509Certificate2? certificate = null, CancellationToken cancellationToken = default)
        {
            CheckExtraction();
            if (Revisions.Count is 0 or > 128) throw new InvalidDataException("Unavailable or excessive PDF revision history.");
            long left = 512L * 1024 * 1024;
            foreach (var revision in Revisions)
            {
                cancellationToken.ThrowIfCancellationRequested();
                ObjectDisposedException.ThrowIf(disposed, this);
                if (revision.ByteLength is not int length || length <= 0 || (left -= length) < 0)
                    throw new InvalidDataException("Unavailable PDF file reference prefix or revision limit.");
                using var prior = revision.Number == Revisions.Count ? null :
                    new PdfDocument(new PdfFile(file.RevisionBytes(revision.Number).ToArray(), password, certificate));
                var source = prior ?? this;
                source.CheckExtraction();
                var uses = source.EnumerateFileReferences(cancellationToken).ToArray();
                var indexed = source.EnumerateFileSpecifications(cancellationToken).ToArray();
                yield return new(revision.Number, uses, indexed);
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal int? GenerationOf(int? id) =>
            id.HasValue && index.TryGetValue(id.Value, out var item) ? item.Generation : null;

        internal PdfFileSpecification FileSpecification(Dict spec, int id, int generation, ref long budget)
        {
            long left = budget;
            byte[]? Bytes(object? value)
            {
                if (Resolve(value) is not byte[] data) return null;
                if ((left -= data.Length) < 0) throw new InvalidDataException("PDF file specification data limit.");
                return data;
            }
            var ids = Array(spec.Get("ID"));
            string? Identifier(int n) => ids.Length == 2 && Bytes(ids[n]) is { } raw ? Convert.ToHexString(raw) : null;
            string[] Keys(string key)
            {
                if (Dictionary(spec.Get(key)) is not { } map) return [];
                if ((left -= map.Count) < 0) throw new InvalidDataException("PDF file specification entry limit.");
                return map.Keys.Where(k => k is "F" or "UF" or "Mac" or "Unix" or "DOS").ToArray();
            }
            var names = new Dictionary<string, byte[]>();
            foreach (string name in new[] { "Unix", "DOS", "Mac" })
                if (Bytes(spec.Get(name)) is { } bytes) names[name] = bytes.ToArray();
            var value = new PdfFileSpecification(id, generation, Name(spec.Get("FS")), Bytes(spec.Get("F"))?.ToArray(),
                Bytes(spec.Get("UF")) is { } uf ? Text(uf) : null, Text(Bytes(spec.Get("Desc"))),
                Resolve(spec.Get("V")) is true, Identifier(0), Identifier(1), Keys("EF"), Keys("RF"))
                { PlatformNames = names, Relationship = Name(spec.Get("AFRelationship")) };
            budget = left;
            return value;
        }
    }
}
