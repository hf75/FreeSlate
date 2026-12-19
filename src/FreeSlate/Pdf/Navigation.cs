using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One-based local page, with coordinates in the destination's default user space.
/// A null coordinate or null/zero XYZ zoom retains the viewer's current value.</summary>
public sealed record PdfDestination(int Page, string Mode, double? Left = null, double? Top = null,
    double? Right = null, double? Bottom = null, double? Zoom = null)
{
    /// <summary>Local structure element used to determine the page of a PDF 2.0 destination.</summary>
    public int? StructureObjectNumber { get; init; }
}

/// <summary>IsName distinguishes old catalog name keys from byte-string keys in a name tree.</summary>
public sealed record PdfNamedDestination(string Name, bool IsName, PdfDestination? Destination);

/// <summary>One instruction from a SetOCGState action. Operation is ON, OFF or Toggle.</summary>
public sealed record PdfLayerChange(int Index, string Operation);

/// <summary>Inert metadata. AnnotationIndex is zero-based in the page Annots array.
/// No payload, filesystem path or remote destination is exposed for executable actions.</summary>
public sealed record PdfAction(string Trigger, int? AnnotationIndex, string Type, string? Name,
    PdfDestination? Destination, string? Uri, IReadOnlyList<PdfAction> Next)
{
    public IReadOnlyList<PdfLayerChange> LayerChanges { get; init; } = [];
    public bool? PreserveRadioGroups { get; init; }
}

public sealed partial class PdfDocument
{
    // 12.3.2. Name-tree keys are byte strings and need not be unique after text decoding.
    readonly HashSet<(string Key,bool Name)> ambiguousDestinations = [];
    void LoadDestinations()
    {
        if (file.Dictionary(file.Catalog.Get("Dests")) is { } dictionary)
            foreach (var item in dictionary) destinations[(item.Key, true)] = item.Value;
        var tree = file.Dictionary(file.Catalog.Get("Names"))?.Get("Dests");
        foreach (var (key, value) in Pairs(tree, "Names"))
        {
            if (key is not byte[] bytes) continue;
            var id = (Encoding.Latin1.GetString(bytes),false);
            if (!destinations.TryAdd(id,value))
            {
                ambiguousDestinations.Add(id);
                destinations[id] = value;
            }
        }
    }

    public IReadOnlyList<PdfNamedDestination> NamedDestinations
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return destinations.Select(pair => new PdfNamedDestination(pair.Key.Name ? pair.Key.Key :
                file.Text(Encoding.Latin1.GetBytes(pair.Key.Key)), pair.Key.Name, ResolveDestination(pair.Value))).ToArray();
        }
    }

    PdfDestination? ResolveDestination(object? value)
    {
        // Bound malformed aliases, including dictionaries whose D entry points back to themselves.
        for (int i = 0; i < 32; i++)
        {
            switch (file.Resolve(value))
            {
                case string name:
                    value = destinations.GetValueOrDefault((name, true));
                    break;
                case byte[] bytes:
                    value = destinations.GetValueOrDefault((Encoding.Latin1.GetString(bytes), false));
                    break;
                case Dict { Stream:null } dictionary when file.Resolve(dictionary.Get("S")) is null or "GoTo" &&
                    dictionary.Get("F") == null:
                    if (StructureDestination(dictionary.Get("SD")) is { } preferred) return preferred;
                    value = dictionary.Get("D");
                    break;
                case object?[] items when items.Length >= 2 && file.Dictionary(items[0]) is { } page:
                    return numbers.TryGetValue(page, out int number) ? View(items, number) : StructureDestination(items);
                default: return null;
            }
        }
        return null;
    }

    internal static int DestinationLength(string mode) => mode switch
    {
        "XYZ" => 5, "Fit" or "FitB" => 2, "FitH" or "FitV" or "FitBH" or "FitBV" => 3,
        "FitR" => 6, _ => 0
    };

    PdfDestination? View(object?[] items, int number)
    {
        double? Number(int index) => items.Length > index && file.Resolve(items[index]) is double n ? n : null;
        string mode = file.Name(items[1]);
        return mode switch
        {
            "XYZ" => new(number, mode, Number(2), Number(3), Zoom: Number(4)),
            "Fit" or "FitB" => new(number, mode),
            "FitH" or "FitBH" => new(number, mode, Top: Number(2)),
            "FitV" or "FitBV" => new(number, mode, Left: Number(2)),
            "FitR" when Number(2) is double left && Number(3) is double bottom &&
                Number(4) is double right && Number(5) is double top =>
                new(number, mode, left, top, right, bottom),
            _ => null
        };
    }

    internal bool ContainsStructureElement(object? raw) =>
        raw is Reference id && Tagged.Objects.TryGetValue(id.Id,out var element) && element.Source == file.Dictionary(raw);

    // 12.3.2.3 and 12.6.4.2. A local structure destination can take precedence
    // only when the element belongs to the actual structure hierarchy.
    bool structureIndexUnavailable;
    PdfDestination? StructureDestination(object? raw)
    {
        if (raw == null || file.Version != "2.0" || structureIndexUnavailable) return null;
        try
        {
            if (file.Resolve(raw) is not object?[] { Length: >= 2 } items ||
                items[0] is not Reference r || file.Dictionary(r) is not { Stream: null } target ||
                file.Resolve(target.Get("Type")) is not (null or "StructElem")) return null;
            string mode = file.Name(items[1]);
            if (items.Length != DestinationLength(mode)) return null;
            for (int i = 2; i < items.Length; i++)
                if (file.Resolve(items[i]) is not (null or double)) return null;
            if (mode == "XYZ" && file.Resolve(items[4]) is < 0.0) return null;
            if (Tagged.Objects.TryGetValue(r.Id,out var element) && element.Source == target &&
                PageCount > 0 && View(items,element.FirstContentPage ?? 1) is { } view)
                return view with { StructureObjectNumber = r.Id };
        }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
        {
            // Avoid repeatedly traversing a damaged structure tree from every bookmark.
            if (tagged == null) structureIndexUnavailable = true;
            file.Warnings.Add("Could not resolve a PDF structure destination.");
        }
        return null;
    }

    PdfDestination? LinkDestination(Dict link, int? page = null) =>
        file.Resolve(link.Get("Dest")) is { } dest ? ResolveDestination(dest) :
        file.Dictionary(link.Get("A")) is { } action ? ActionDestination(action, page) : null;

    internal PdfDestination? ActionDestination(Dict action, int? page)
    {
        // A D entry on GoToR, GoToE, Launch, etc. must never become a local link.
        var type = file.Name(action.Get("S"));
        if (type == "GoTo") return StructureDestination(action.Get("SD")) ?? ResolveDestination(action.Get("D"));
        if (type == "GoToDp") return PartDestination(action.Get("Dp"));
        if (type != "Named") return null;
        int? target = file.Name(action.Get("N")) switch
        {
            "FirstPage" => 1,
            "LastPage" => PageCount,
            "NextPage" when page < PageCount => page + 1,
            "PrevPage" when page > 1 => page - 1,
            _ => null
        };
        return target is int n ? new(n, "XYZ") : null;
    }

    /// <summary>12.6. Catalog OpenAction may be an explicit destination or an action dictionary.</summary>
    public PdfAction? OpenAction
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            int budget = 8192;
            return file.Resolve(file.Catalog.Get("OpenAction")) switch
            {
                Dict d => DescribeAction(d, "OpenAction", null, null, ref budget),
                object?[] destination => DirectAction(destination, "OpenAction", null),
                _ => null
            };
        }
    }

    PdfAction DirectAction(object? value, string trigger, int? index) =>
        new(trigger, index, "GoTo", null, ResolveDestination(value), null, []);

    PdfAction? DescribeAction(Dict action, string trigger, int? page, int? index, ref int budget)
    {
        int left=budget;
        List<PdfAction> root=[];
        var parents=new Stack<List<PdfAction>>();
        parents.Push(root);
        ActionWalk.Run(file,action,(d,depth)=>
        {
            var next=new List<PdfAction>();
            parents.Peek().Add(ActionInfo(d,depth==0 ? trigger : "Next",page,index,next.AsReadOnly(),ref left));
            parents.Push(next);
            return true;
        },()=>left--,leave:()=>parents.Pop(),stop:()=>left<=0);
        budget=left;
        return root.FirstOrDefault();
    }

    PdfAction ActionInfo(Dict action,string trigger,int? page,int? index,IReadOnlyList<PdfAction> next,ref int budget)
    {
        var type=file.Name(action.Get("S"));
        var resultAction = new PdfAction(trigger, index, type, type == "Named" ? file.Name(action.Get("N")) : null,
            ActionDestination(action, page), ActionUri(file, action), next);
        if (type != "SetOCGState") return resultAction;
        var changes = new List<PdfLayerChange>();
        string? operation = null;
        foreach (var item in file.Array(action.Get("State")))
        {
            if (--budget < 0) break;
            switch (file.Resolve(item))
            {
                case string name:
                    operation = name is "ON" or "OFF" or "Toggle" ? name : null;
                    break;
                case Dict group when operation != null && layerIndices.TryGetValue(group, out int layer):
                    changes.Add(new(layer, operation));
                    break;
            }
        }
        return resultAction with
        {
            LayerChanges = changes,
            PreserveRadioGroups = file.Resolve(action.Get("PreserveRB")) is not false
        };
    }

    void AdditionalActions(Dict owner, int? page, int? index, List<PdfAction> result, ref int budget)
    {
        if (file.Dictionary(owner.Get("AA")) is not { } extra) return;
        foreach (var pair in extra)
        {
            if (budget <= 0) break;
            if (file.Dictionary(pair.Value) is { } d &&
                DescribeAction(d, pair.Key, page, index, ref budget) is { } action) result.Add(action);
        }
    }

    /// <summary>Additional actions from the catalog AA dictionary, separate from OpenAction.</summary>
    public IReadOnlyList<PdfAction> DocumentActions
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            int budget = 8192;
            var result = new List<PdfAction>();
            AdditionalActions(file.Catalog, null, null, result, ref budget);
            return result;
        }
    }

    internal IEnumerable<int> LinkTargets(int number)
    {
        foreach (var raw in file.Array(Page(number).Page.Get("Annots")))
            if (file.Dictionary(raw) is { } annotation && file.Name(annotation.Get("Subtype"))=="Link" &&
                LinkDestination(annotation,number) is { } target) yield return target.Page;
    }

    /// <summary>Includes page and annotation additional actions, even on hidden annotations.
    /// Trigger names follow the PDF AA keys, e.g. O for page open or U for mouse up.</summary>
    public IReadOnlyList<PdfAction> PageActions(int number)
    {
        var page = Page(number).Page;
        var result = new List<PdfAction>();
        int budget = 8192;
        AdditionalActions(page, number, null, result, ref budget);
        var annotations = file.Array(page.Get("Annots"));
        for (int i = 0; i < annotations.Length && budget > 0; i++)
        {
            if (file.Dictionary(annotations[i]) is not { } annotation) continue;
            if (file.Resolve(annotation.Get("Dest")) is { } dest)
            {
                budget--;
                result.Add(DirectAction(dest, "Dest", i));
            }
            else if (file.Name(annotation.Get("Subtype"))!="Movie" && file.Dictionary(annotation.Get("A")) is { } d &&
                DescribeAction(d, "A", number, i, ref budget) is { } action) result.Add(action);
            AdditionalActions(annotation, number, i, result, ref budget);
        }
        return result;
    }
}
