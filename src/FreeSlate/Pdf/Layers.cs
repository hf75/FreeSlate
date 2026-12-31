using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Index 0 is the default configuration, followed by the entries in Configs.</summary>
public sealed record PdfLayerConfiguration(int Index, string Name, string Creator, string BaseState,
    IReadOnlyList<string> Intent);

/// <summary>Optional identity used only for explicit PDF User usage rules.</summary>
public sealed record PdfLayerUser(string? Name = null, string? Title = null, string? Organization = null);

// Ignoring an intent is different from forcing the corresponding groups ON. For example,
// an ignored group may not veto an AllOff membership test.
sealed class LayerVisibility : HashSet<Dict>
{
    public IReadOnlyDictionary<Dict,int>? Registered { get; set; }
    public HashSet<Dict> Ignored { get; } = [];
    public bool IgnoreAll { get; set; }
    public bool MissingProperties { get; set; }
}

public sealed partial class PdfDocument
{
    readonly List<Dict> layerConfigs = [];
    readonly Dictionary<Dict, int> layerIndices = [];
    readonly List<PdfLayerConfiguration> layerDetails = [];
    readonly HashSet<Dict> baseHidden = [], viewHidden = [];
    readonly Dictionary<Dict, bool> manualLayers = [];
    int currentConfig = -1;
    string activeLayerUsage = "View";
    double viewZoom = 1;
    string viewLanguage = "";
    PdfLayerUser? viewUser;

    public IReadOnlyList<PdfLayerConfiguration> LayerConfigurations => layerDetails;

    string[] LayerIntents(Dict d) => file.Resolve(d.Get("Intent")) switch
    {
        string name => [name],
        object?[] items => items.Select(item => file.Name(item)).Where(x => x.Length != 0).ToArray(),
        _ => ["View"]
    };

    void InitializeLayerConfigurations()
    {
        if (file.Dictionary(file.Catalog.Get("OCProperties")) is not { } props)
        {
            // 8.11.4.2. Missing properties disable optional-content semantics.
            // Treating all groups as ON would still hide AnyOff memberships.
            hidden.MissingProperties = true;
            return;
        }
        hidden.Registered = layerIndices;
        foreach (var item in file.Array(props.Get("OCGs")))
            if (file.Dictionary(item) is { } group && layerIndices.TryAdd(group, layerObjects.Count))
                layerObjects.Add(group);
        void Add(Dict config)
        {
            layerDetails.Add(new(layerConfigs.Count, file.Text(config.Get("Name")), file.Text(config.Get("Creator")),
                file.Name(config.Get("BaseState"), "ON"), LayerIntents(config)));
            layerConfigs.Add(config);
        }
        Add(file.Dictionary(props.Get("D")) ?? new());
        foreach (var item in file.Array(props.Get("Configs")))
            if (file.Dictionary(item) is { } config) Add(config);
        ConfigureLayers();
    }

    /// <summary>ISO 32000-1, 8.11.4. Recalculate future reads using View, Print or Export.
    /// A zoom of 1 represents 100%. Printing and exporting leave the underlying view intact.
    /// Changing configurations clears manual overrides. The default language is the UI culture.</summary>
    public void ConfigureLayers(int config = 0, string usage = "View", double zoom = 1,
        string? language = null, PdfLayerUser? user = null)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (config < 0 || config >= Math.Max(1, layerConfigs.Count)) throw new ArgumentOutOfRangeException(nameof(config));
        if (!double.IsFinite(zoom) || zoom <= 0) throw new ArgumentOutOfRangeException(nameof(zoom));
        activeLayerUsage = NormalizeUsage(usage);
        viewZoom = zoom;
        if (layerConfigs.Count == 0) return; // Annotation print flags still apply.
        var d = layerConfigs[config];
        if (currentConfig != config)
        {
            currentConfig = config;
            manualLayers.Clear();
            lockedLayers.Clear();
            hidden.Ignored.Clear();
            baseHidden.Clear();
            switch (layerDetails[config].BaseState)
            {
                case "OFF": baseHidden.UnionWith(layerObjects); break;
                case "Unchanged": baseHidden.UnionWith(viewHidden); break;
            }
            IEnumerable<Dict> Groups(string key) => file.Array(d.Get(key)).Select(file.Dictionary).OfType<Dict>();
            baseHidden.UnionWith(Groups("OFF"));
            baseHidden.ExceptWith(Groups("ON"));
            lockedLayers.UnionWith(Groups("Locked"));
            var intents = new HashSet<string>(layerDetails[config].Intent);
            hidden.IgnoreAll = intents.Count == 0;
            if (!intents.Contains("All"))
                foreach (var group in layerObjects)
                    if (!LayerIntents(group).Any(intents.Contains)) hidden.Ignored.Add(group);
        }

        viewLanguage = language ?? CultureInfo.CurrentUICulture.Name;
        viewUser = user;
        viewHidden.Clear();
        viewHidden.UnionWith(baseHidden);
        ApplyUsage(d, "View", viewHidden);
        foreach (var (group, visible) in manualLayers) SetVisible(viewHidden, group, visible);
        ApplyLayerEvent();
    }

    // 8.11.4.5. Importing graphics in PDF 1.7 starts at the default
    // configuration, independently of interactive changes and AS events.
    LayerVisibility InitialLayers()
    {
        var result = new LayerVisibility { MissingProperties=hidden.MissingProperties, Registered=layerIndices };
        if (layerConfigs.Count == 0) return result;
        var defaults = layerConfigs[0];
        if (file.Name(defaults.Get("BaseState")) == "OFF") result.UnionWith(layerObjects);
        foreach (var raw in file.Array(defaults.Get("OFF")))
            if (file.Dictionary(raw) is { } off) result.Add(off);
        foreach (var raw in file.Array(defaults.Get("ON")))
            if (file.Dictionary(raw) is { } on) result.Remove(on);
        var intents = new HashSet<string>(layerDetails[0].Intent);
        result.IgnoreAll = intents.Count == 0;
        if (!intents.Contains("All"))
            foreach (var group in layerObjects)
                if (!LayerIntents(group).Any(intents.Contains)) result.Ignored.Add(group);
        return result;
    }

    /// <summary>Preview the document's initial default layer settings,
    /// without manual changes or automatic usage adjustments. The print
    /// option honours print flags on annotations and image alternates.</summary>
    public PdfPageResult ReadPageWithInitialLayers(int number, bool printing = false)
    {
        CheckExtraction();
        var page = Page(number);
        return RenderPage(page,number,false,initialLayers:InitialLayers(),layerEvent:printing ? "Print" : "View");
    }

    static string NormalizeUsage(string usage) => usage?.ToUpperInvariant() switch
    {
        "VIEW" => "View", "PRINT" => "Print", "EXPORT" => "Export",
        _ => throw new ArgumentException("Expected View, Print or Export.", nameof(usage))
    };

    void ApplyLayerEvent()
    {
        hidden.Clear();
        hidden.UnionWith(viewHidden);
        if (activeLayerUsage != "View" && currentConfig >= 0)
            ApplyUsage(layerConfigs[currentConfig], activeLayerUsage, hidden);
    }

    /// <summary>Read one page with a temporary View, Print or Export event, preserving
    /// the current configuration, manual changes, language and zoom even if rendering fails.</summary>
    public PdfPageResult ReadPageForUsage(int number, string usage)
    {
        CheckExtraction();
        return DisplayPageForUsage(number, usage);
    }

    internal PdfPageResult DisplayPageForUsage(int number, string usage, PrintDevice? device = null,
        PdfPageBox box = PdfPageBox.CropBox, ReferenceView? references = null, bool preferred = false, PdfPage? printFrame = null)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        var previous = activeLayerUsage;
        var next = NormalizeUsage(usage);
        var frame = printFrame ?? (preferred ? PresentedPage(number,PreferredFrame(next == "Print")) : FramedPage(number,box));
        if (next == previous) return RenderPage(frame, number, false, device, references:references);
        var previousHidden = hidden.ToArray();
        try
        {
            activeLayerUsage = next;
            ApplyLayerEvent();
            return RenderPage(frame, number, false, device, references:references);
        }
        finally
        {
            activeLayerUsage = previous;
            hidden.Clear();
            hidden.UnionWith(previousHidden);
        }
    }

    /// <summary>Return to the default configuration, discarding manual changes and transient event state.</summary>
    public void ResetLayers()
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        currentConfig = -1;
        viewHidden.Clear();
        ConfigureLayers();
    }

    /// <summary>Shows the same layers as the document of which this one is a copy.</summary>
    void ShowLayersOf(PdfDocument source)
    {
        for (int i = 0; i < Math.Min(layerObjects.Count, source.layerObjects.Count); i++)
        {
            SetVisible(viewHidden, layerObjects[i], !source.viewHidden.Contains(source.layerObjects[i]));
            SetVisible(hidden, layerObjects[i], !source.hidden.Contains(source.layerObjects[i]));
        }
        (activeLayerUsage, viewZoom) = (source.activeLayerUsage, source.viewZoom);
    }

    static void SetVisible(HashSet<Dict> off, Dict group, bool visible)
    {
        if (visible) off.Remove(group);
        else off.Add(group);
    }

    void SetManualLayerState(Dict group, bool visible, bool preserveRadio = true, bool action = false)
    {
        void Set(Dict d, bool on)
        {
            manualLayers[d] = on;
            SetVisible(viewHidden, d, on);
            SetVisible(hidden, d, on);
        }
        if (visible && preserveRadio)
        {
            // An explicit [] disables radio groups. A null value inherits D.
            var radio = file.Resolve(layerConfigs[currentConfig].Get("RBGroups")) ?? layerConfigs[0].Get("RBGroups");
            var peers = new HashSet<Dict>();
            int remaining = 1_000_000;
            foreach (var row in file.Array(radio))
            {
                var references = file.Array(row);
                if ((remaining -= references.Length + 1) < 0) throw new InvalidDataException("PDF radio group limit.");
                var members = references.Select(file.Dictionary).OfType<Dict>().ToArray();
                if (members.Contains(group)) peers.UnionWith(members);
            }
            peers.Remove(group);
            if (!action && peers.Any(peer => lockedLayers.Contains(peer) && !viewHidden.Contains(peer)))
                throw new InvalidOperationException("Another PDF layer in this radio group is locked on.");
            foreach (var peer in peers)
                if (action || !lockedLayers.Contains(peer)) Set(peer, false);
        }
        Set(group, visible);
    }

    void ApplyUsage(Dict config, string usage, HashSet<Dict> off)
    {
        // A missing category gives no recommendation. If multiple recommendations apply,
        // a single OFF takes precedence, regardless of category or rule ordering.
        Dictionary<Dict, bool> recommendations = [];
        int remaining = 1_000_000;
        foreach (var item in file.Array(config.Get("AS")))
        {
            if (file.Dictionary(item) is not { } rule || file.Name(rule.Get("Event")) != usage) continue;
            var categories = file.Array(rule.Get("Category"));
            var members = file.Array(rule.Get("OCGs"));
            if ((remaining -= categories.Length + members.Length) < 0)
                throw new InvalidDataException("PDF optional content usage limit.");
            var keys = categories.Select(x => file.Name(x))
                .Where(x => x is "View" or "Print" or "Export" or "Zoom" or "Language" or "User").Distinct().ToArray();
            if (keys.Length == 0) continue;
            var groups = members.Select(file.Dictionary).OfType<Dict>().ToArray();
            Dict? Usage(Dict group) => file.Dictionary(group.Get("Usage"));
            bool Exact(Dict? lang) => viewLanguage.Length > 0 &&
                viewLanguage.Equals(file.Text(lang?.Get("Lang")), StringComparison.OrdinalIgnoreCase);
            bool exact = keys.Contains("Language") && groups.Any(group => Exact(file.Dictionary(Usage(group)?.Get("Language"))));
            foreach (var group in groups)
            {
                if (Usage(group) is not { } information) continue;
                foreach (string key in keys)
                {
                    if (file.Dictionary(information.Get(key)) is not { } entry) continue;
                    bool? state = key switch
                    {
                        "View" or "Print" or "Export" => file.Name(entry.Get(key + "State")) switch
                        {
                            "ON" => true, "OFF" => false, _ => null
                        },
                        "Zoom" => viewZoom >= file.Num(entry.Get("min")) && viewZoom < file.Num(entry.Get("max"), double.PositiveInfinity),
                        "Language" => exact ? Exact(entry) : viewLanguage.Length != 0 &&
                            file.Name(entry.Get("Preferred")) == "ON" &&
                            viewLanguage.Split('-')[0].Equals(file.Text(entry.Get("Lang")).Split('-')[0], StringComparison.OrdinalIgnoreCase),
                        "User" => MatchLayerUser(entry, viewUser),
                        _ => null
                    };
                    if (state.HasValue) recommendations[group] = state.Value && recommendations.GetValueOrDefault(group, true);
                }
            }
        }
        foreach (var (group, visible) in recommendations) SetVisible(off, group, visible);
    }

    bool? MatchLayerUser(Dict entry, PdfLayerUser? user)
    {
        var identity = file.Name(entry.Get("Type")) switch
        {
            "Ind" => user?.Name, "Ttl" => user?.Title, "Org" => user?.Organization,
            _ => null
        };
        if (identity == null) return false;
        return file.Resolve(entry.Get("Name")) switch
        {
            object?[] names => names.Any(x => file.Text(x) == identity),
            byte[] name => file.Text(name) == identity,
            _ => null
        };
    }
}
