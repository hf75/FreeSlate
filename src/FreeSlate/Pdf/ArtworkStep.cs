namespace FreeSlate;

// ISO 32000-2 EC3, issue 156, Table 323a. STEP AP 242 node references
// identify occurrences by UUID. Display captions cannot stand in for an ID.
sealed partial class ArtworkInstance
{
    internal Dictionary<Guid,string>? StepNames;

    internal void IndexStep(PdfArtwork artwork,PdfArtworkModel model)
    {
        var ids=new Dictionary<Guid,string>();
        foreach (var part in model.Parts)
        {
            if (part.Identifier is not { } name) continue;
            if (!Guid.TryParse(name,out var id) || !ids.TryAdd(id,name))
                throw new InvalidDataException("A STEP part needs a unique AP 242 UUID.");
        }
        // Views have already been filtered to the selected RichMedia
        // instance. Check inactive presets too, before publishing the model.
        foreach (var view in artwork.Views)
            foreach (var node in view.Nodes)
                if (!Guid.TryParse(node.Name,out var id) || !ids.ContainsKey(id))
                    throw new InvalidDataException("No matching STEP AP 242 node in this instance.");
        StepNames=ids;
    }

    internal bool NodeVisible(string? name,HashSet<string> visible)
    {
        if (name==null) return true;
        if (StepNames==null) return visible.Contains(name);
        return Guid.TryParse(name,out var id) && StepNames.TryGetValue(id,out var key) && visible.Contains(key);
    }

    internal string NodeKey(string name)
    {
        if (StepNames==null) return name;
        if (Guid.TryParse(name,out var id) && StepNames.TryGetValue(id,out var key)) return key;
        throw new InvalidDataException("Unknown STEP AP 242 occurrence.");
    }
}
