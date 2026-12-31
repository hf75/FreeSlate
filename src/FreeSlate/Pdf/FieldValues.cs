using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

// Caller-owned arrays are never retained. Viewer snapshots are bound to a source
// digest by PdfChanges. An edit does not mutate the parsed PDF object graph.
internal sealed record PdfFieldEdit(string[] Values, int[] Indices, string? Formatted, string? Rich, bool Calculated, uint? Color);

public sealed partial class PdfDocument
{
    // Keep input dictionaries and byte ranges intact. Each page interpreter sees only
    // the changed widgets, including all instances of one field on different pages.
    sealed record FieldBinding(PdfFormField Field, Dict Owner, Dict[] Widgets, string[] OnStates)
    {
        internal Dict[] Owners { get; init; } = [Owner];
        internal HashSet<Dict>? Repeated { get; init; }
        internal Dict[] ActionOwners { get; init; } = Owner.Get("AA") == null ? [] : [Owner];
        internal object? Default { get; init; }
        internal object? RawValue { get; init; }
    }
    readonly Dictionary<string, FieldBinding?> bindings = new(StringComparer.Ordinal);
    readonly Dictionary<string, PdfFieldEdit> fieldChanges = new(StringComparer.Ordinal);
    readonly Dictionary<Dict, Dict> widgetOverrides = [];
    readonly Dictionary<Dict, string> fieldNames = [];
    readonly Dictionary<string, object?> fieldDefaults = new(StringComparer.Ordinal);
    readonly HashSet<string> defaulted = new(StringComparer.Ordinal);

    FieldBinding RegisterField(PdfFormField field, Dict owner, Dict[] widgets, string[] exports, int maxLength,
        object? value,object? defaults)
    {
        if (field.Type == "Tx" && maxLength >= 0) field.MaxLength = maxLength;
        if (field.Type == "Ch")
        {
            var selected = new ChoiceItems(field.Choices,exports).Match(field.Values,file.Numbers(owner.Get("I")));
            field.SelectedIndices = Array.AsReadOnly(selected);
            if (selected.Length > 0 && selected.Length == field.Values.Count)
                field = field with { Values = Array.AsReadOnly(selected.Select(i => exports[i]).ToArray()) };
        }
        string[] states = [];
        if (field.Type == "Btn" && (field.Flags & (1 << 16)) == 0)
        {
            bool radio = (field.Flags & (1 << 15)) != 0;
            states = widgets.Select((widget, i) =>
            {
                var ap = file.Dictionary(file.Dictionary(widget.Get("AP"))?.Get("N"));
                return (ap is { Stream: null } ? ap.Keys.FirstOrDefault(k => k != "Off") : null)
                    ?? (radio ? i.ToString(CultureInfo.InvariantCulture) : "Yes");
            }).ToArray();
            if (HasXfa && widgets.Length == 1 && file.Name(widgets[0].Get("Subtype")) != "Widget" &&
                exports.Length > 0 && xfaMerge?.Find(field.Name) != null)
            {
                var options = exports;
                states = Enumerable.Range(0,options.Length).Select(i => XfaState(options,i)).ToArray();
            }
            else if (exports.Length != widgets.Length) exports = states;
            // AS selects among children even if two widgets use the same AP
            // key or the same export string. A missing AS can be inferred from V.
            string current = field.Values.FirstOrDefault() ?? "Off";
            var explicitState = widgets.Select(w => file.Resolve(w.Get("AS")) as string).ToArray();
            var selected = Enumerable.Range(0,widgets.Length).Where(i =>
                explicitState[i] is not (null or "Off")).ToArray();
            if (selected.Length == 0 && current != "Off" && explicitState.All(x => x == null))
            {
                selected = Enumerable.Range(0,states.Length).Where(i => states[i] == current).ToArray();
                if (selected.Length == 0) selected = Enumerable.Range(0,widgets.Length).Where(i => exports[i] == current).ToArray();
            }
            if (selected.Length > 0)
            {
                if (radio && (field.Flags & (1 << 25)) == 0) selected = [selected[0]];
                field = field with { Values = Array.AsReadOnly(new[] { exports[selected[0]] }) };
            }
            else if (field.Values.Count > 0 && explicitState.Any(x => x != null))
                field = field with { Values = Array.AsReadOnly(new[] { "Off" }) };
            field.SelectedIndices = Array.AsReadOnly(selected);
        }
        field.ExportValues = Array.AsReadOnly(exports);
        return new(field,owner,widgets,states) { Default = defaults, RawValue = value };
    }

    // A qualified name can occur in several terminal field dictionaries
    // (12.7.4.2). Keep a single edit and submission item, but patch each
    // owner and each widget. Conservatively refuse conflicting controls.
    IReadOnlyList<PdfFormField> CombineFields(List<FieldBinding> items)
    {
        var result = new List<PdfFormField>();
        foreach (var group in items.GroupBy(b => b.Field.Name,StringComparer.Ordinal))
        {
            var first = group.First();
            var field = first.Field;
            fieldDefaults[group.Key] = first.Default;
            if (group.Count() == 1) bindings[group.Key] = first;
            else if (group.Key.Length > 0 && field.Type is "Tx" or "Ch" or "Btn" &&
                group.Skip(1).All(b => SameField(first,b)))
            {
                field = field with { Pages = Array.AsReadOnly(group.SelectMany(b => b.Field.Pages).Distinct().Order().ToArray()) };
                var actions = group.Where(b => b.Owner.Get("AA") != null).Select(b => b.Owner).ToArray();
                var owners = group.Select(b => b.Owner).ToArray();
                bindings[group.Key] = first with
                {
                    Field = field, Widgets = group.SelectMany(b => b.Widgets).ToArray(),
                    Owners = owners, ActionOwners = actions, Repeated = owners.ToHashSet()
                };
            }
            else
            {
                bindings[group.Key] = null;
                result.AddRange(group.Select(b => b.Field));
                continue;
            }
            result.Add(field);
        }
        return result.AsReadOnly();
    }

    bool SameField(FieldBinding first,FieldBinding other)
    {
        var a = first.Field;
        var b = other.Field;
        return a.Type == b.Type && a.Flags == b.Flags && a.MaxLength == b.MaxLength && a.MappingName == b.MappingName &&
            !IsPassword(a) && a.Values.SequenceEqual(b.Values) && a.SelectedIndices.SequenceEqual(b.SelectedIndices) &&
            first.OnStates.SequenceEqual(other.OnStates) && a.Choices.SequenceEqual(b.Choices) &&
            a.ExportValues.SequenceEqual(b.ExportValues) &&
            SameFieldValue(first.RawValue,other.RawValue) && SameFieldValue(first.Default,other.Default);
    }

    bool SameFieldValue(object? a, object? b)
    {
        bool Scalar(object? left, object? right) => (file.Resolve(left),file.Resolve(right)) switch
        {
            (null,null) => true, (byte[] x,byte[] y) => file.Text(x) == file.Text(y),
            (string x,string y) => x == y, _ => false
        };
        if (a is object?[] items && b is object?[] other)
            return items.Length == other.Length && items.Zip(other).All(p => Scalar(p.First,p.Second));
        return Scalar(a,b);
    }

    IReadOnlyList<PdfFormField> CurrentFields()
    {
        fieldList ??= ReadFields();
        if (fieldChanges.Count == 0 && !UsesXfaLayout && xfaByName.Count == 0) return fieldList;
        return fieldList.Select(f =>
        {
            f = CurrentXfaChoices(f);
            if (xfaByName.TryGetValue(f.Name,out var item) && xfaLocations.TryGetValue(item,out var ids))
                f = f with { Pages = Array.AsReadOnly(ids.ToArray()) };
            return fieldChanges.TryGetValue(f.Name, out var values) && !IsPassword(f)
                ? f with { Values = Array.AsReadOnly(values.Values), SelectedIndices = Array.AsReadOnly(values.Indices),
                    FormattedValue = values.Formatted } : f;
        }).ToArray();
    }

    static bool IsPassword(PdfFormField field) => field.Type == "Tx" && (field.Flags & 8192) != 0;
    static bool CanFill(PdfFormField field) => (field.Flags & 1) == 0 &&
        (field.Type is "Tx" or "Ch" || field.Type == "Btn" && (field.Flags & 65536) == 0);

    // Whoever makes a form gives values to all of its fields.
    bool authoring;
    bool MayFill(PdfFormField field) => CanFill(authoring ? field with { Flags = field.Flags & ~1 } : field);

    FieldBinding Binding(string name)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        fieldList ??= ReadFields();
        if (!bindings.TryGetValue(name, out var binding)) throw new ArgumentException("Unknown PDF field.", nameof(name));
        if (binding == null) throw new InvalidOperationException("Ambiguous PDF field name.");
        var field = CurrentXfaChoices(binding.Field);
        return ReferenceEquals(field,binding.Field) ? binding : binding with { Field = field };
    }

    /// <summary>Change an AcroForm value for subsequent reads, rendering and static export.</summary>
    public void SetFieldValue(string name, string value) => SetFieldValues(name, value);

    /// <summary>Pass export values, not display labels. Use an empty array to clear a selection.</summary>
    public void SetFieldValues(string name, params string[] values) => SetValues(name, values, false);

    /// <summary>Select specific items by zero-based Opt position or button
    /// widget position. Useful when different choices export the same text.</summary>
    public void SetFieldSelection(string name, params int[] indices)
    {
        var selected = ValidateSelection(name, indices);
        var field = Binding(name).Field;
        SetValues(name,selected.Select(i => field.ExportValues[i]).ToArray(),false,selected);
    }

    int[] ValidateSelection(string name, int[] indices)
    {
        ArgumentNullException.ThrowIfNull(indices);
        var field = Binding(name).Field;
        if (field.Type is not ("Ch" or "Btn") || indices.Length > 65536 ||
            indices.Any(i => (uint)i >= field.ExportValues.Count) ||
            indices.Length != indices.Distinct().Count() || field.Type == "Btn" && indices.Length > 1)
            throw new ArgumentException("Invalid PDF field selection.",nameof(indices));
        return indices.Order().ToArray();
    }

    internal Dictionary<string,PdfFieldEdit> CaptureFormEdits() =>
        fieldChanges.Where(p => !defaulted.Contains(p.Key)).ToDictionary(p => p.Key,p => p.Value,StringComparer.Ordinal);

    internal void ReplayFormEdits(IReadOnlyDictionary<string,PdfFieldEdit> edits)
    {
        foreach (var (name,e) in edits)
            SetValues(name,e.Values,false,e.Indices.Length == 0 ? null : e.Indices,e.Formatted,e.Rich,e.Calculated,e.Color);
    }

    void AssignValues(string name, string[] values, bool fromDefault, int[]? specific = null, string? formatted = null,
        string? rich = null, bool calculated = false, uint? color = null)
    {
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        ArgumentNullException.ThrowIfNull(values);
        var (field, _, widgets, states) = Binding(name);
        if (!MayFill(field) && !(calculated && field.Type is "Tx" or "Ch")) throw new InvalidOperationException("PDF field is read-only or cannot be filled.");
        if (!SignatureRestrictions.CanChangeField(name))
            throw new UnauthorizedAccessException("A PDF signature locks this form field.");
        int flags = field.Flags;
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        CheckFieldValues(values);
        if (values.Length > 1 && (field.Type != "Ch" || (flags & (1 << 21)) == 0 || (flags & (1 << 17)) != 0))
            throw new ArgumentException("PDF field requires a single value.", nameof(values));

        string value = values.FirstOrDefault() ?? "";
        int[] selected = [];
        bool radio = field.Type == "Btn" && (flags & (1 << 15)) != 0;
        var exports = field.ExportValues;
        switch (field.Type)
        {
            case "Tx":
                if ((flags & (1 << 12)) == 0 && value.AsSpan().ContainsAny('\r', '\n'))
                    throw new ArgumentException("Line break in single-line PDF field.", nameof(values));
                if (field.MaxLength is int max && value.Replace("\r\n","\n").EnumerateRunes().Count() > max)
                    throw new ArgumentException("PDF field MaxLen exceeded.", nameof(values));
                values = fromDefault && values.Length == 0 ? [] : [value];
                break;
            case "Ch":
                bool editable = (flags & (3 << 17)) == (3 << 17);
                selected = specific ?? new ChoiceItems(field.Choices,exports).Match(values,[],!fromDefault);
                if (!editable && selected.Length != values.Length)
                    throw new ArgumentException("Invalid or duplicate PDF choice.", nameof(values));
                values = selected.Length == 0 ? values.ToArray() : selected.Select(i => exports[i]).ToArray();
                break;
            case "Btn":
                if (specific is not { Length: >0 } && (values.Length == 0 || value == "Off" ||
                    value.Length == 0 && !(fromDefault ? states : exports).Contains("")))
                {
                    if (!fromDefault && radio && (flags & (1 << 14)) != 0) throw new InvalidOperationException("Radio group cannot be deselected.");
                    value = "Off";
                }
                else
                {
                    selected = specific ?? (fromDefault ? Enumerable.Range(0, states.Length).Where(i => states[i] == value).ToArray() : []);
                    if (selected.Length == 0) selected = Enumerable.Range(0, exports.Count).Where(i => exports[i] == value).ToArray();
                    if (selected.Length == 0) selected = Enumerable.Range(0, states.Length).Where(i => states[i] == value).ToArray();
                    if (selected.Length == 0) throw new ArgumentException("Unknown PDF button state.", nameof(values));
                    int chosen = selected[0];
                    if (radio && (flags & (1 << 25)) == 0) selected = [chosen];
                    else selected = Enumerable.Range(0,states.Length).Where(i => states[i] == states[chosen]).ToArray();
                    value = exports[selected[0]];
                }
                values = fromDefault && values.Length == 0 ? [] : [value];
                break;
        }

        if (!fromDefault && !calculated)
            CheckFieldFit(field,widgets,formatted ?? value,rich);
        if (fromDefault) defaulted.Add(name);
        else defaulted.Remove(name);
        var edit = fieldChanges[name] = new(values,selected,formatted,rich,calculated,color);
        var on = selected.ToHashSet();
        object raw = values.Length == 1 ? values[0] : values.Cast<object>().ToArray();
        object[] indices = selected.Select(i => (object)(double)i).ToArray();
        for (int i = 0; i < widgets.Length; i++)
        {
            var copy = new Dict { WidgetEdit = edit, WidgetOwner = file.FieldParent(widgets[i]) };
            foreach (var pair in widgets[i]) copy[pair.Key] = pair.Value;
            copy["V"] = raw;
            if (field.Type == "Tx") copy["RV"] = rich ?? "";
            if (field.Type == "Btn")
            {
                int slot = i % states.Length;
                copy["AS"] = on.Contains(slot) ? states[slot] : "Off";
            }
            if (field.Type == "Ch")
            {
                copy["I"] = indices;
                if (selected.Length > 0) copy["TI"] = (double)selected[0];
            }
            widgetOverrides[widgets[i]] = copy;
        }
    }

    /// <summary>Restore the exact value and appearance in the opened file.</summary>
    public void ResetFieldValue(string name)
    {
        var binding = Binding(name);
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        if (!fieldChanges.Remove(name)) return;
        defaulted.Remove(name);
        foreach (var widget in binding.Widgets) widgetOverrides.Remove(widget);
        if (xfaByName.TryGetValue(name,out var item))
        {
            foreach (var (other,_) in LinkedControls(item))
            {
                fieldChanges.Remove(other);
                defaulted.Remove(other);
                foreach (var widget in Binding(other).Widgets) widgetOverrides.Remove(widget);
            }
            RefreshXfa();
        }
    }

    public void ResetFieldValues()
    {
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        defaulted.Clear();
        fieldChanges.Clear();
        widgetOverrides.Clear();
        RefreshXfa();
    }

    static readonly XNamespace Xfdf = "http://ns.adobe.com/xfdf/";

    /// <summary>Write a data-only XFDF. Password, no-export, signature and push button fields are omitted.</summary>
    public void WriteXfdf(Stream output)
    {
        CheckExtraction();
        WriteXfdf(output,Fields.Where(field => !string.IsNullOrEmpty(field.Name) && (field.Flags & 4) == 0 &&
            CanFill(field) && !IsPassword(field) && xfaByName.GetValueOrDefault(field.Name)?.Private != true &&
            !(field.Type == "Tx" && (field.Flags & (1 << 20)) != 0)));
    }

    static void WriteXfdf(Stream output,IEnumerable<PdfFormField> fields)
    {
        var root = new XElement(Xfdf + "fields");
        var branches = new Dictionary<(XElement, string), XElement>();
        foreach (var field in fields)
        {
            var parent = root;
            var parts = field.Name.Split('.');
            if (field.Name.Length > 65_536) throw new InvalidDataException("XFDF field name limit.");
            foreach (var part in parts)
            {
                if (!branches.TryGetValue((parent, part), out var child))
                {
                    child = new XElement(Xfdf + "field", new XAttribute("name", part));
                    branches.Add((parent, part), child);
                    parent.Add(child);
                }
                parent = child;
            }
            foreach (var value in field.Values) parent.Add(new XElement(Xfdf + "value", value));
        }
        using var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize });
        new XElement(Xfdf + "xfdf", new XAttribute(XNamespace.Xml + "space", "preserve"), root).Save(writer);
    }

    /// <summary>Read only XFDF field data. Reject invalid updates as a unit. File links and actions are ignored.</summary>
    public void ReadXfdf(Stream input)
    {
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        using var reader = XmlReader.Create(input, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 4_194_304
        });
        var root = XElement.Load(reader, LoadOptions.PreserveWhitespace);
        if (root.Name != Xfdf + "xfdf" || root.Element(Xfdf + "fields") is not { } fields)
            throw new InvalidDataException("Expected XFDF fields.");
        var updates = new Dictionary<string, string[]>(StringComparer.Ordinal);
        var pending = new Stack<(XElement Node, string Prefix)>();
        pending.Push((fields,""));
        int characters = 32_000_000;
        int visits = 131_072;
        while (pending.TryPop(out var branch))
        {
            foreach (var child in branch.Node.Elements(Xfdf + "field"))
            {
                if (--visits < 0 || (string?)child.Attribute("name") is not { Length: > 0 } part)
                    throw new InvalidDataException("Missing or excessive XFDF field name.");
                var name = branch.Prefix + part;
                if (name.Length > 65_536 || (characters -= name.Length) < 0)
                    throw new InvalidDataException("XFDF field name limit.");
                if (child.Elements(Xfdf + "field").Any()) pending.Push((child, name + "."));
                else if (!updates.TryAdd(name, child.Elements(Xfdf + "value").Select(x => x.Value).ToArray()))
                    throw new InvalidDataException("Duplicate XFDF field.");
            }
        }
        var prior = CaptureFields();
        try
        {
            foreach (var (name, values) in updates)
            {
                if (IsPassword(Binding(name).Field) || xfaByName.GetValueOrDefault(name)?.Private == true)
                    throw new InvalidDataException("XFDF cannot set a password field.");
                SetFieldValues(name, values);
            }
        }
        catch
        {
            RestoreFields(prior);
            throw;
        }
    }
}
