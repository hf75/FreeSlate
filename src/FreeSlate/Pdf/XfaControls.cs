using System.Xml.Linq;
using FreeSlate.Pdf;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    readonly Dictionary<string,XfaInstance> xfaByName = new(StringComparer.Ordinal);
    readonly Dictionary<XfaInstance,FieldBinding?> xfaFields = [];
    readonly HashSet<Dict> xfaSynthetic = [];
    readonly Dictionary<string,string> xfaEditNames = new(StringComparer.Ordinal);

    static (string[] Labels,string[] Exports) XfaOptions(XfaInstance control)
    {
        if (control.Choices is { } choices) return (choices.Labels,choices.Exports);
        if (control.IsExclusive)
        {
            var members = control.Children.Where(m => m.Kind == "checkButton").ToArray();
            return (members.Select(m => Value(Child(m.Source,"caption") ?? m.Source)?.Value ??
                    Attr(m.Source,"name")).ToArray(),
                members.Select(m => Child(m.Source,"items")?.Elements().FirstOrDefault()?.Value ?? "1").ToArray());
        }
        var lists = control.Source.Elements().Where(e => e.Name.LocalName == "items").Take(2).ToArray();
        if (lists.Length == 0) return ([],[]);
        int saved = lists.Length == 1 || Attr(lists[0],"save") == "1" ? 0 : 1;
        string[] names = lists[lists.Length-1-saved].Elements().Select(e => e.Value).ToArray();
        string[] exports = lists[saved].Elements().Select(e => e.Value).ToArray();
        return (names.Length == exports.Length ? names : exports,exports);
    }

    static string XfaOff(XfaInstance item) => item.IsExclusive ? "" :
        Child(item.Source,"items")?.Elements().ElementAtOrDefault(1)?.Value ?? "0";

    static string XfaTextValue(XfaInstance item,IReadOnlyList<string> values) =>
        item.Kind is "exclGroup" or "checkButton" && (values.Count == 0 || values[0] == "Off")
            ? XfaOff(item) : string.Join('\n',values);

    static string[] XfaStored(XfaInstance item)
    {
        if (item.Private || item.Kind is "button" or "signature" or "imageEdit") return [];
        string? value = item.Initial;
        if (item.IsExclusive)
        {
            value ??= item.Children.Where(n => n.Kind == "checkButton")
                .Select(n => n.Initial == (Child(n.Source,"items")?.Elements().FirstOrDefault()?.Value ?? "1") ? n.Initial : null)
                .FirstOrDefault(v => !string.IsNullOrEmpty(v));
        }
        if (item.Kind is "exclGroup" or "checkButton" && (string.IsNullOrEmpty(value) || value == XfaOff(item))) return ["Off"];
        if (value == null || item.Multi && value == "") return [];
        if (item.Multi) return value.ReplaceLineEndings("\n").Split('\n');
        return [value];
    }

    // Only current controls are exposed to the editor. Hidden, password and
    // image data are never converted to an ordinary text input.
    void BindXfaControls(List<FieldBinding> all)
    {
        if (!HasXfa) return;
        _ = Dataset;
        if (xfaMerge == null) return;
        foreach (var binding in all)
        {
            if (xfaMerge.Find(binding.Field.Name) is not { } item) continue;
            xfaByName[binding.Field.Name] = item;
            if (!xfaFields.TryAdd(item,binding) && xfaFields[item]?.Field.Name != binding.Field.Name)
                xfaFields[item] = null;
        }
        if (!UsesXfaLayout) return;
        long budget = 32_000_000;
        foreach (var item in xfaMerge.Fields)
        {
            if (item.Private || item.Omitted || item.Kind is "imageEdit" or "button" or "signature" ||
                !xfaLocations.TryGetValue(item,out var locations)) continue;
            if (xfaFields.TryGetValue(item,out var prior))
            {
                if (prior == null) continue;
                xfaEditNames[item.Path] = prior.Field.Name;
                continue;
            }
            var control = item.Control;
            string type = item.Kind switch { "checkButton" or "exclGroup" => "Btn", "choiceList" => "Ch", _ => "Tx" };
            int flags = item.Writable ? 0 : 1;
            if (Attr(Child(item.Source,"validate"),"nullTest") == "error") flags |= 2;
            if (Attr(Child(item.Source,"bind"),"match") == "none") flags |= 4;
            if (item.IsExclusive) flags |= 1<<15;
            if (type == "Tx" && Attr(control,"multiLine") == "1") flags |= 1<<12;
            if (type == "Ch")
            {
                if (item.Multi) flags |= 1<<21;
                else if (Attr(control,"open") != "always") flags |= 1<<17;
                if (Attr(control,"textEntry") == "1" && (flags & (1<<17)) != 0) flags |= 1<<18;
                if (Attr(control,"commitOn") == "select") flags |= 1<<26;
            }
            var (names,exports) = XfaOptions(item);
            if (item.Kind == "checkButton")
            {
                exports = [exports.FirstOrDefault() ?? "1"];
                names = exports;
            }
            var raw = XfaStored(item);
            if (type == "Tx" && raw.Length == 1 && raw[0].AsSpan().ContainsAny('\r','\n')) flags |= 1<<12;
            string caption = Child(item.Source,"caption") is { } label ? Value(label)?.Value ?? "" : "";
            budget -= caption.Length + raw.Sum(s => (long)s.Length+1) +
                names.Sum(s => (long)s.Length+1) + exports.Sum(s => (long)s.Length+1);
            if (budget < 0) throw new InvalidDataException("XFA projected field size limit.");
            var field = new PdfFormField(item.Path,type,flags,Array.AsReadOnly(raw),
                Array.AsReadOnly(names),Array.AsReadOnly(locations.ToArray()),caption)
            {
                ExportValues = Array.AsReadOnly(exports),
                MaxLength = type == "Tx" && Number(Value(item.Source),"maxChars") is > 0 and var max ? max : null,
                SelectedIndices = Array.AsReadOnly(new ChoiceItems(names,exports).Match(raw,[],true))
            };
            var owner = new Dict();
            var b = new FieldBinding(field,owner,[],type == "Btn" ? exports : []);
            all.Add(b);
            xfaSynthetic.Add(owner);
            xfaFields[item] = b;
            xfaEditNames[item.Path] = field.Name;
            xfaByName[field.Name] = item;
        }
    }

    PdfFormField CurrentXfaChoices(PdfFormField original)
    {
        var item = xfaByName.GetValueOrDefault(original.Name);
        if (item?.Private == true) return original with { Values = [], Choices = [], ExportValues = [], SelectedIndices = [], FormattedValue = null };
        if (original.Type != "Ch" || item?.Choices is not { } choices) return original;
        return original with
        {
            Choices = Array.AsReadOnly(choices.Labels),
            ExportValues = Array.AsReadOnly(choices.Exports),
            SelectedIndices = Array.AsReadOnly(new ChoiceItems(choices.Labels,choices.Exports).Match(original.Values,[],true))
        };
    }

    bool XfaEditable(string name) => !xfaByName.TryGetValue(name,out var item) ||
        xfaFields.GetValueOrDefault(item) != null && item.Writable;
}
