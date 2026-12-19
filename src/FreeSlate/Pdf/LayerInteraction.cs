using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A non-selectable group label has a null LayerIndex. Depth is zero-based.</summary>
public sealed record PdfLayerEntry(int? LayerIndex, string Label, int Depth);

/// <summary>Session state for switching between native and web views of one revision.</summary>
public sealed class PdfLayerState
{
    internal PdfLayerState(string source, int config, (int? Object, string Name, bool Off, bool? Manual)[] items) =>
        (Source, Configuration, Items) = (source, config, items);
    internal string Source { get; }
    public int Configuration { get; }
    internal (int? Object, string Name, bool Off, bool? Manual)[] Items { get; }
}

public sealed partial class PdfDocument
{
    public int ActiveLayerConfiguration => Math.Max(0, currentConfig);

    public PdfLayerState CaptureLayerState()
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        return new(SourceSha256, ActiveLayerConfiguration, layerObjects.Select(group => (group.Number, file.Text(group.Get("Name")),
            baseHidden.Contains(group), manualLayers.TryGetValue(group, out bool visible) ? (bool?)visible : null)).ToArray());
    }

    /// <summary>Restore the active configuration and explicit state changes. Retains the new view's zoom, language and usage.</summary>
    public void RestoreLayerState(PdfLayerState state)
    {
        ArgumentNullException.ThrowIfNull(state);
        ObjectDisposedException.ThrowIf(disposed, this);
        if (state.Source != SourceSha256 || state.Items.Length != layerObjects.Count || layerObjects.Where((g, i) =>
            g.Number != state.Items[i].Object || file.Text(g.Get("Name")) != state.Items[i].Name).Any())
            throw new ArgumentException("The saved layer state belongs to another document.", nameof(state));
        ConfigureLayers(state.Configuration, activeLayerUsage, viewZoom, viewLanguage, viewUser);
        manualLayers.Clear();
        for (int i = 0; i < state.Items.Length; i++)
        {
            var item = state.Items[i];
            SetVisible(baseHidden, layerObjects[i], !item.Off);
            if (item.Manual is bool visible) manualLayers[layerObjects[i]] = visible;
        }
        ConfigureLayers(state.Configuration, activeLayerUsage, viewZoom, viewLanguage, viewUser);
    }

    /// <summary>Handle a user-selected SetOCGState annotation. Does not dispatch scripts, launch files,
    /// navigate externally or follow arbitrary action chains. The annotation index is zero-based within Annots.</summary>
    public bool ActivateLayerLink(int page, int annotationIndex)
    {
        var items = file.Array(Page(page).Page.Get("Annots"));
        if ((uint)annotationIndex >= items.Length || currentConfig < 0 ||
            file.Dictionary(items[annotationIndex]) is not { } link || link.Get("Dest") != null ||
            file.Dictionary(link.Get("A")) is not { } action || file.Name(action.Get("S")) != "SetOCGState") return false;
        return RunLocalActions(action, page, layersOnly: true).Applied.Count != 0;
    }

    /// <summary>Groups in the author-supplied panel order, with nested headings. For VisiblePages,
    /// pass the one-based pages currently visible to restrict the list to referenced groups.</summary>
    public IReadOnlyList<PdfLayerEntry> LayerPanel(params int[] visiblePages)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (currentConfig < 0) return [];
        var config = layerConfigs[currentConfig];
        var order = file.Array(file.Resolve(config.Get("Order")) ?? layerConfigs[0].Get("Order"));
        HashSet<Dict>? used = null;
        int budget = 1_000_000;
        if (visiblePages.Length != 0 && file.Name(config.Get("ListMode")) == "VisiblePages")
        {
            var scan = new Interpreter.LayerScan();
            var visited = new HashSet<int>();
            used = scan.Used;
            foreach (int number in visiblePages)
            {
                if (!visited.Add(number)) continue;
                var page = Page(number);
                try { new Interpreter(file, fonts, hidden, page, _ => null).FindPageLayers(scan); }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                {
                    // Retain access to all author-listed layers if a damaged
                    // program or processing limit prevents a complete scan.
                    file.Warnings.Add("Incomplete layer usage scan. Showing all listed layers.");
                    used = null;
                    break;
                }
            }
        }
        var result = new List<PdfLayerEntry>();
        Stack<int> headings = [];
        file.WalkLayerOrder(order,(group,level)=>
        {
            if (!layerIndices.TryGetValue(group,out int index)) return false;
            if (used == null || used.Contains(group))
                result.Add(new(index,file.Text(group.Get("Name")),level));
            return true;
        },(title,level)=>
        {
            headings.Push(result.Count);
            result.Add(new(null,file.Text(title),level));
        },()=>
        {
            int start = headings.Pop();
            if (result.Count == start+1) result.RemoveAt(start);
        },count=>
        {
            if ((budget-=count) < 0) throw new InvalidDataException("PDF layer order limit.");
        });
        return result;
    }
}
