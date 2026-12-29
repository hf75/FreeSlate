namespace FreeSlate.Pdf;

/// <summary>7.8.3. What the programs of a document draw, and which names of their resources they use for it. A dictionary of
/// resources often names much more, for example when the pages of a long document share one.</summary>
/// <param name="reader">Reads the programs. Any page will do.</param>
sealed class ResourceUse(PdfFile file,PdfFile.PlannedObjects objects,Interpreter reader,CancellationToken token)
{
    internal static readonly string[] Categories = ["ExtGState","ColorSpace","Pattern","Shading","XObject","Font","Properties"];
    readonly HashSet<(Dict Program,Dict Resources)> seen = [];
    readonly HashSet<Dict> fonts = new(ReferenceEqualityComparer.Instance);
    readonly Stack<(byte[] Program,Dict Resources)> open = new();
    int remaining = 20_000_000;

    /// <summary>The names in use, by the dictionary that has the resources of one kind. Null if nobody can tell, because a program
    /// cannot be read to its end.</summary>
    internal Dictionary<Dict,HashSet<string>?> Names { get; } = new(ReferenceEqualityComparer.Instance);

    /// <summary>The forms and pictures that something draws.</summary>
    internal HashSet<Reference> Drawn { get; } = [];

    /// <summary>What says on which layers something is, as the programs and the things they draw have it.</summary>
    internal HashSet<Dict> Layers { get; } = new(ReferenceEqualityComparer.Instance);

    /// <summary>All of the resources count as used.</summary>
    internal void Keep(Dict? resources)
    {
        if (resources == null) return;
        foreach (string category in Categories)
            if (objects.Dictionary(resources.Get(category)) is { } names)
            {
                Names[names] = null;
                if (category == "Properties")
                    foreach (var list in names.Values) Layer(list);
            }
    }

    internal void Layer(object? raw)
    {
        if (objects.Dictionary(raw) is { } layer) Layers.Add(layer);
    }

    /// <summary>Follow the program of a page, and everything it draws.</summary>
    internal void Follow(byte[] program,Dict resources)
    {
        open.Push((program,resources));
        Drain();
    }

    /// <summary>Follow the program of an object, for example of the look of an annotation.</summary>
    internal void Follow(object? raw,Dict around)
    {
        Lead("XObject",raw,around);
        Drain();
    }

    void Drain()
    {
        while (open.TryPop(out var next))
        {
            token.ThrowIfCancellationRequested();
            var used = new HashSet<(string Category,string Name)>();
            ProgramEdit.Used(reader.Operations(next.Program,next.Resources,out bool complete,token),used);
            if (!complete) Keep(next.Resources);
            foreach (var (category,name) in used.ToArray())
            {
                var item = objects.Dictionary(objects.Dictionary(next.Resources.Get(category))?.Get(name));
                // 8.9.5.2. Some programs give the color space of a picture by a name of the program that draws it.
                if (category is "XObject" or "Shading" && item?.Get("ColorSpace") is string space) used.Add(("ColorSpace",space));
            }
            foreach (string category in Categories)
            {
                if (objects.Dictionary(next.Resources.Get(category)) is not { } names) continue;
                var own = used.Where(u => u.Category == category).Select(u => u.Name);
                if (!Names.TryGetValue(names,out var known)) Names[names] = own.ToHashSet(StringComparer.Ordinal);
                else known?.UnionWith(own);
            }
            foreach (var (category,name) in used) Lead(category,objects.Dictionary(next.Resources.Get(category))?.Get(name),next.Resources);
        }
    }

    void Lead(string category,object? raw,Dict around)
    {
        if (--remaining < 0) throw new InvalidDataException("PDF resource limit.");
        if (objects.Dictionary(raw) is not { } item) return;
        switch (category)
        {
            case "XObject" when item.Stream != null:
                Layer(item.Get("OC"));
                if (raw is Reference r) Drawn.Add(objects.Final(r));
                if (objects.Name(item.Get("Subtype")) == "Form") Enter(item,Around(item,around));
                foreach (string key in new[] { "SMask","Mask" }) Lead("XObject",item.Get(key),around);
                foreach (var other in objects.Array(item.Get("Alternates")))
                    if (objects.Dictionary(other) is { } alternate)
                    {
                        Layer(alternate.Get("OC"));
                        if (alternate.Get("Image") is Reference image) Drawn.Add(objects.Final(image));
                    }
                break;
            case "Pattern":
                if (item.Stream != null) Enter(item,Around(item,around));
                else Lead("ExtGState",item.Get("ExtGState"),around);
                break;
            case "ExtGState":
                Lead("XObject",objects.Dictionary(item.Get("SMask"))?.Get("G"),around);
                if (objects.Array(item.Get("Font")) is [var font,_]) Lead("Font",font,around);
                break;
            case "Font" when objects.Dictionary(item.Get("CharProcs")) is { } letters && fonts.Add(item):
                // 9.6.4. Every letter of such a font is a program.
                foreach (var letter in letters.Values)
                    if (objects.Dictionary(letter) is { Stream:not null } program) Enter(program,Around(program,Around(item,around)));
                break;
            case "Properties": Layer(item); break;
        }
    }

    Dict Around(Dict item,Dict around) => objects.Dictionary(item.Get("Resources")) is { Stream:null } own ? own : around;

    void Enter(Dict item,Dict resources)
    {
        if (!seen.Add((item,resources))) return;
        try { open.Push((file.Decode(item),resources)); }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { Keep(resources); }
    }
}
