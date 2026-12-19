namespace FreeSlate.Pdf;

// Import a bounded resource graph into a different object number space.
// References are assigned before traversing children so shared and circular
// resources stay shared. Active entries and links back to a source container
// are outside the graphics data needed by field and annotation appearances.
sealed class ObjectTransfer(PdfFile source,ObjectPlan target,Func<Dict,Reference>? captureLayer = null,
    CancellationToken token = default)
{
    readonly Dictionary<Reference,Reference> copied = [];
    int remaining = 1_000_000;
    long bytes = PdfFile.Limit;

    internal Reference? PageFallback { get; set; }
    internal void Map(Reference old,Reference id) => copied.Add(old,id);

    enum Role { Ordinary, Resources, Names }
    internal object? Copy(object? value,int depth = 0) => Copy(value,depth,Role.Ordinary);
    internal object? Resources(object? value) => Copy(value,0,Role.Resources);

    // In a snapshot, capture the effective membership in the source.
    // The target has its own layer names, intents and usage applications.
    bool Layer(object? item,Role role) => captureLayer != null && role == Role.Ordinary &&
        item is Dict { Stream:null } d && source.Name(d.Get("Type")) is "OCG" or "OCMD";

    object? Copy(object? value,int depth,Role role)
    {
        if ((remaining & 255) == 0) token.ThrowIfCancellationRequested();
        if (depth > 64 || --remaining < 0) throw new InvalidDataException("PDF resource graph limit.");
        if (value is Reference original)
        {
            if (copied.TryGetValue(original,out var previous)) return previous;
            if (source.Resolve(original) is not { } entry) return null;
            if (Layer(entry,role))
            {
                var group = captureLayer!((Dict)entry);
                copied.Add(original,group);
                return group;
            }
            var id = target.Add(null);
            copied.Add(original,id);
            target.Added[id.Id-target.First] = Copy(entry,depth+1,role);
            return id;
        }
        if (value is object?[] items)
        {
            if (items.Length > remaining) throw new InvalidDataException("PDF resource array limit.");
            return items.Select(i => Copy(i,depth+1)).ToArray();
        }
        if (value is byte[] data && (bytes -= data.Length) < 0)
            throw new InvalidDataException("PDF resource string limit.");
        if (value is not Dict dict) return value;
        if (Layer(dict,role)) return captureLayer!(dict);
        if (captureLayer != null && role == Role.Ordinary &&
            (source.Name(dict.Get("Type")) is "EmbeddedFile" or "Filespec" or "Annot" or "StructElem" ||
             source.PostScriptObject(dict)))
            throw new InvalidDataException("A referenced page requires self-contained PDF graphics.");
        if (role == Role.Ordinary && (source.Name(dict.Get("Type")) is "Pages" or "Page" or "Template" or "Catalog" or "Action" or "Sig" or "XRef" ||
            source.Name(dict.Get("S")) is "JavaScript" or "Launch" or "SubmitForm" or "ImportData"))
            throw new InvalidDataException("Unexpected non-graphic resource in PDF appearance.");
        var copy = new Dict();
        if (dict.Stream != null)
        {
            if (dict.Get("F") != null || dict.OpenEmbedded != null)
                throw new UnauthorizedAccessException("External or protected PDF resource.");
            source.CheckAssetGrant(dict);
            if ((bytes -= dict.Stream.Length) < 0) throw new InvalidDataException("PDF resource stream limit.");
            copy.Stream = dict.Stream;
        }
        foreach (var (key,item) in dict)
        {
            if (role == Role.Ordinary && key is "AA" or "JS" or "OpenAction" or "JavaScript" or "AdditionalActions" ||
                dict.Stream != null && key is "Length" or "DL") continue;
            if (captureLayer != null && role == Role.Ordinary &&
                (key is "Metadata" or "PieceInfo" or "AF" or "OPI" ||
                 dict.Stream != null && key is "StructParent" or "StructParents" or "Ref")) continue;
            if (dict.ExplicitCryptFilter != null && key is "Filter" or "DecodeParms")
            {
                if (source.Resolve(item) is object?[] { Length: >1 } parameters) copy[key] = Copy(parameters[1..],depth+1);
                continue;
            }
            var next = captureLayer == null ? Role.Ordinary : role switch
            {
                Role.Resources when key != "ProcSet" => Role.Names,
                Role.Ordinary when key == "Resources" => Role.Resources,
                Role.Ordinary when key == "CharProcs" => Role.Names,
                _ => Role.Ordinary
            };
            copy[key] = Copy(item,depth+1,next);
        }
        if (PageFallback != null && role == Role.Ordinary)
        {
            var subtype = source.Name(dict.Get("Subtype"));
            if ((subtype == "Form" && dict.Stream != null || subtype == "Type3") &&
                (source.Resolve(dict.Get("Resources")) == null || subtype == "Form" && source.Version is "1.0" or "1.1"))
                copy["Resources"] = PageFallback;
        }
        return copy;
    }
}
