using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfAnnotationVisibility(int Page, int Index, bool Hidden);

/// <summary>Local effects of one explicit request. Navigation is returned to the caller.
/// Blocked actions and their descendants do not run. No script or payload is returned.</summary>
public sealed record PdfActionResult(PdfDestination? Destination, IReadOnlyList<string> Applied,
    IReadOnlyList<string> Blocked, IReadOnlyList<string> ResetFields)
{
    public IReadOnlyList<PdfPageTransition> Transitions { get; internal init; } = [];
}

/// <summary>Session-only action effects for reopening the same revision. Contains no form values.</summary>
public sealed class PdfActionState
{
    internal PdfActionState(string source, string[] defaults, PdfAnnotationVisibility[] annotations) =>
        (Source, Defaults, Annotations) = (source, defaults, annotations);
    internal string Source { get; }
    internal string[] Defaults { get; }
    internal PdfAnnotationVisibility[] Annotations { get; }
}

public sealed partial class PdfDocument
{
    /// <summary>Raised synchronously at each Trans action after preceding changes
    /// are visible and before successors run. Capture the page now or complete the
    /// transition before returning. Do not dispatch further actions from the handler.</summary>
    public event Action<int,PdfPageTransition>? ActionTransition;

    public IReadOnlyList<PdfAnnotationVisibility> AnnotationVisibilityChanges
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return file.HiddenAnnotations.Select(p => new PdfAnnotationVisibility(p.Key.Page, p.Key.Index, p.Value)).ToArray();
        }
    }

    public PdfActionState CaptureActionState() => new(SourceSha256, defaulted.ToArray(), AnnotationVisibilityChanges.ToArray());

    sealed record SavedFields(Dictionary<string, PdfFieldEdit> Values, Dictionary<Dict, Dict> Widgets, HashSet<string> Defaults);
    // Values and widget copies are replaced, never edited in place.
    SavedFields CaptureFields() => new(new(fieldChanges), new(widgetOverrides), new(defaulted));
    void RestoreFields(SavedFields state)
    {
        ResetFieldValues();
        foreach (var pair in state.Values) fieldChanges.Add(pair.Key, pair.Value);
        foreach (var pair in state.Widgets) widgetOverrides.Add(pair.Key, pair.Value);
        defaulted.UnionWith(state.Defaults);
        RefreshXfa();
    }

    /// <summary>Reapply action effects before replaying further edits. Layer state is stored separately.</summary>
    public void RestoreActionState(PdfActionState state)
    {
        ArgumentNullException.ThrowIfNull(state);
        ObjectDisposedException.ThrowIf(disposed, this);
        if (state.Source != SourceSha256)
            throw new ArgumentException("Action state belongs to another PDF revision.", nameof(state));
        var previous = CaptureFields();
        try
        {
            foreach (var name in previous.Defaults) ResetFieldValue(name);
            int remaining = 8_388_608;
            foreach (var name in state.Defaults) ApplyDefault(name, ref remaining);
        }
        catch
        {
            RestoreFields(previous);
            throw;
        }
        file.HiddenAnnotations.Clear();
        foreach (var item in state.Annotations) file.HiddenAnnotations[(item.Page, item.Index)] = item.Hidden;
    }

    // 12.7.5.3 (1.7). ResetForm uses inheritable DV, unlike ResetFieldValue,
    // which undoes an edit and restores the original V and appearance.
    void ApplyDefault(string name, ref int remaining)
    {
        var field = Binding(name).Field;
        object? value = fieldDefaults[name];
        if (field.Type == "Tx" && value is Dict { Stream: not null } stream) value = file.Decode(stream);
        object?[] items = value == null ? [] : value as object?[] ?? [value];
        if (items.Length > 65536 || items.Length > 1 && (field.Type != "Ch" || (field.Flags & (1 << 21)) == 0))
            throw new InvalidDataException("Invalid PDF field default.");
        var defaults = new string[items.Length];
        int length = 0;
        for (int i = 0; i < items.Length; i++)
        {
            var raw = file.Resolve(items[i]);
            int size = raw switch
            {
                byte[] bytes => bytes.Length,
                string text => text.Length,
                _ => throw new InvalidDataException("Invalid PDF field default.")
            };
            if (size > 2_097_155 || (remaining -= size + 1) < 0)
                throw new InvalidDataException("PDF field default size limit.");
            defaults[i] = file.Text(raw);
            if ((length += defaults[i].Length) > 1_048_576)
                throw new InvalidDataException("PDF field default size limit.");
        }
        SetValues(name, defaults, true);
    }

    /// <summary>Explicitly request an annotation action or page AA event. Pages start at 1.
    /// Use a zero-based Annots index, or null for a page event. A also accepts a direct Dest.</summary>
    public PdfActionResult ApplyLocalAction(int page, int? annotationIndex, string trigger = "A") =>
        DispatchOwner(page,annotationIndex,trigger,null);

    PdfActionResult DispatchOwner(int page,int? annotationIndex,string trigger,ActionRoute? route,
        CancellationToken cancellationToken=default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF action dispatch.");
        RequirePresentation();
        var owner = Page(page).Page;
        if (annotationIndex is int index)
        {
            var annotations = file.Array(owner.Get("Annots"));
            if ((uint)index >= annotations.Length || file.Dictionary(annotations[index]) is not { } target)
                throw new ArgumentOutOfRangeException(nameof(annotationIndex));
            owner = target;
            if (file.IgnoredLegacyAnnotation(owner) is { } ignored) return new(null, [], [ignored], []);
            if (trigger is "A" or "Dest" && file.Resolve(owner.Get("Dest")) is { } dest)
                return LocalDestination(dest);
            if (trigger == "A") return RunLocalActions(owner.Get("A"), page, route:route,cancellationToken:cancellationToken);
        }
        return RunLocalActions(file.Dictionary(owner.Get("AA"))?.Get(trigger), page, route:route,cancellationToken:cancellationToken);
    }

    /// <summary>Explicitly request OpenAction or an additional catalog action. Never called by Open.</summary>
    public PdfActionResult ApplyLocalDocumentAction(string trigger, int currentPage = 1) =>
        DispatchCatalog(trigger,currentPage,null);

    PdfActionResult DispatchCatalog(string trigger, int currentPage, ActionRoute? route,CancellationToken cancellationToken=default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF action dispatch.");
        RequirePresentation();
        _ = Page(currentPage);
        var raw = trigger == "OpenAction" ? file.Catalog.Get(trigger) : file.Dictionary(file.Catalog.Get("AA"))?.Get(trigger);
        if (trigger == "OpenAction" && file.Resolve(raw) is object?[] dest) return LocalDestination(dest);
        return RunLocalActions(raw, currentPage, route:route,cancellationToken:cancellationToken);
    }

    PdfActionResult LocalDestination(object? raw) => ResolveDestination(raw) is { } dest
        ? new(dest, ["GoTo"], [], []) : new(null, [], ["GoTo"], []);

    PdfActionResult RunLocalActions(object? start, int page, bool layersOnly = false, ActionRoute? route = null,
        CancellationToken cancellationToken=default)
    {
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF action dispatch.");
        RequirePresentation();
        var transitions = new List<PdfPageTransition>();
        if (file.Dictionary(start) is not { Stream: null } action) return new(null, [], [], []);
        var applied = new List<string>();
        var blocked = new List<string>();
        var reset = new HashSet<string>(StringComparer.Ordinal);
        PdfDestination? destination = null;
        SavedFields? oldFields = null;
        PdfLayerState? oldLayers = null;
        Dictionary<(int Page, int Index), bool>? oldVisibility = null;
        int count = 0, work = 2_000_000, defaultBudget = 8_388_608;
        void Charge(int units = 1)
        {
            if (units > work) throw new InvalidDataException("PDF local action work limit.");
            work -= units;
        }

        HashSet<string> TargetNames(object?[] targets, HashSet<Dict>? annotations = null)
        {
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (var raw in targets)
            {
                Charge();
                if (file.Resolve(raw) is byte[] text)
                {
                    if (text.Length > 8192) throw new InvalidDataException("PDF action field name limit.");
                    names.Add(file.Text(text));
                }
                else if (file.Dictionary(raw) is { } d)
                {
                    if (annotations != null) annotations.Add(d);
                    else if (fieldNames.TryGetValue(d, out var name)) names.Add(name);
                    else throw new InvalidDataException("Unknown PDF action field reference.");
                }
                else throw new InvalidDataException("Invalid PDF action target.");
            }
            return names;
        }

        bool Matches(HashSet<string> names, string name)
        {
            if (names.Count == 0) return false;
            if (name.Length > 4096) throw new InvalidDataException("PDF action field name limit.");
            for (int end = name.Length; end > 0; end = name.LastIndexOf('.', end - 1))
            {
                Charge();
                if (names.Contains(name[..end])) return true;
            }
            return false;
        }

        void Reset(Dict d)
        {
            fieldList ??= ReadFields();
            var raw = file.Resolve(d.Get("Fields"));
            if (raw is not (null or object?[]) || file.Resolve(d.Get("Flags")) is not (null or 0d or 1d))
                throw new InvalidDataException("Invalid PDF ResetForm operands.");
            var names = TargetNames(raw as object?[] ?? []);
            bool exclude = file.Num(d.Get("Flags")) == 1;
            oldFields ??= CaptureFields();
            foreach (var field in fieldList)
            {
                Charge();
                if (!CanFill(field) || !SignatureRestrictions.CanChangeField(field.Name) || raw != null && Matches(names, field.Name) == exclude) continue;
                var binding = Binding(field.Name);
                Charge(binding.Widgets.Length + field.ExportValues.Count);
                ApplyDefault(field.Name, ref defaultBudget);
                reset.Add(field.Name);
            }
        }

        void Hide(Dict d)
        {
            if (file.Resolve(d.Get("H")) is not (null or bool) || file.Resolve(d.Get("T")) is not { } raw)
                throw new InvalidDataException("Invalid PDF Hide operands.");
            bool hide = file.Resolve(d.Get("H")) is not false;
            var targets = new HashSet<Dict>();
            var names = TargetNames(raw as object?[] ?? [raw], targets);
            if (names.Count > 0)
            {
                fieldList ??= ReadFields();
                foreach (var binding in bindings.Values)
                {
                    Charge();
                    if (binding == null || !Matches(names, binding.Field.Name)) continue;
                    Charge(binding.Widgets.Length);
                    targets.UnionWith(binding.Widgets);
                }
            }
            oldVisibility ??= new(file.HiddenAnnotations);
            for (int n = 1; n <= pages.Count; n++)
            {
                Charge();
                var items = file.Array(pages[n - 1].Page.Get("Annots"));
                Charge(items.Length);
                for (int i = 0; i < items.Length; i++)
                    if (file.Dictionary(items[i]) is { } annotation && targets.Contains(annotation))
                        file.HiddenAnnotations[(n, i)] = hide;
            }
        }

        void ChangeLayers(Dict d)
        {
            if (file.Resolve(d.Get("State")) is not object?[] items ||
                file.Resolve(d.Get("PreserveRB")) is not (null or bool))
                throw new InvalidDataException("Invalid SetOCGState parameters.");
            oldLayers ??= CaptureLayerState();
            int cost = 1;
            foreach (var row in file.Array(layerConfigs[currentConfig].Get("RBGroups") ?? layerConfigs[0].Get("RBGroups")))
            {
                Charge(1 + file.Array(row).Length);
                cost += file.Array(row).Length + 1;
            }
            string? mode = null;
            bool needsGroup = false;
            bool preserve = file.Resolve(d.Get("PreserveRB")) is not false;
            foreach (var item in items)
            {
                Charge();
                if (file.Resolve(item) is string op)
                {
                    if (needsGroup || op is not ("ON" or "OFF" or "Toggle"))
                        throw new InvalidDataException("Invalid SetOCGState operation.");
                    mode = op;
                    needsGroup = true;
                    continue;
                }
                if (mode == null || item is not Reference || file.Dictionary(item) is not { } group || !layerIndices.ContainsKey(group))
                    throw new InvalidDataException("Invalid SetOCGState operand.");
                Charge(cost);
                needsGroup = false;
                SetManualLayerState(group, mode == "Toggle" ? viewHidden.Contains(group) : mode == "ON", preserve, action: true);
            }
            if (needsGroup) throw new InvalidDataException("Missing SetOCGState operand.");
        }

        PdfDestination? ThreadTarget(Dict d)
        {
            if (file.Resolve(d.Get("F")) != null) return null;
            var id=file.Resolve(d.Get("D"));
            object bead=file.Resolve(d.Get("B")) ?? 0d;
            if (id is double && !file.IntegerValue(id) || bead is double && !file.IntegerValue(bead)) return null;
            return ArticleTarget(id,id is byte[] ? file.Text(id) : null,bead,()=>Charge());
        }

        bool Visit(Dict d,int depth)
        {
            string kind = file.Name(d.Get("S"));
            Charge(kind.Length+1);
            if (layersOnly && kind != "SetOCGState") return false;
            if (kind == "JavaScript" && SuppressRequirementHandler(d))
            {
                blocked.Add(kind);
                return false;
            }
            switch (kind)
            {
                case "GoTo" or "GoToDp" or "Named" or "Thread":
                    var next = kind == "Thread" ? ThreadTarget(d) : ActionDestination(d, destination?.Page ?? page);
                    if (next != null) destination = next;
                    else if (kind != "Named" || file.Name(d.Get("N")) is not ("NextPage" or "PrevPage"))
                    {
                        if ((kind == "Named" || kind == "Thread" && file.Resolve(d.Get("F")) != null) &&
                            OfferAction(route,page,d,kind,depth>0)) break;
                        blocked.Add(kind);
                        return false;
                    }
                    break;
                case "Hide": Hide(d); break;
                case "ResetForm" when !UsesXfaLayout && AccessRights.CanFillForms: Reset(d); break;
                case "SetOCGState" when currentConfig >= 0: ChangeLayers(d); break;
                case "Trans" when file.Dictionary(d.Get("Trans")) is { Stream: null } transition:
                    var effect=TransitionParameters(transition);
                    transitions.Add(effect);
                    if (ActionTransition is { } display)
                    {
                        if (oldLayers!=null) ApplyLayerEvent();
                        inActionCallback=true;
                        try { display(destination?.Page ?? page,effect); }
                        finally { inActionCallback=false; }
                    }
                    break;
                default:
                    if (OfferAction(route,page,d,kind,depth>0)) break;
                    blocked.Add(kind);
                    return false;
            }
            applied.Add(kind);
            return true;
        }

        try
        {
            ActionWalk.Run(file,action,Visit,()=>
            {
                Charge();
                cancellationToken.ThrowIfCancellationRequested();
                if (++count>65_536) throw new InvalidDataException("Excessive PDF action chain.");
            },
            cycle:_=>throw new InvalidDataException("Circular or excessive PDF action chain."),
            invalid:()=>throw new InvalidDataException("Invalid PDF Next action."));
            cancellationToken.ThrowIfCancellationRequested();
            if (oldLayers != null) ApplyLayerEvent();
            return new(destination, applied, blocked, reset.ToArray()) { Transitions = transitions };
        }
        catch
        {
            if (oldFields != null) RestoreFields(oldFields);
            if (oldVisibility != null)
            {
                file.HiddenAnnotations.Clear();
                foreach (var pair in oldVisibility) file.HiddenAnnotations.Add(pair.Key, pair.Value);
            }
            if (oldLayers != null) RestoreLayerState(oldLayers);
            throw;
        }
    }
}
