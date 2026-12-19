using System.Text;
using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// The opening host works on the bounded, expanded form tree. An occurrence
// can have a different value, visibility and break decision from its siblings.
sealed class XfaOpening(IPdfXfaRenderingScripts host, HashSet<string> warnings, CancellationToken token)
{
    sealed record Step(XfaInstance Item, XElement Owner, XElement Code, PdfXfaScriptNotice Notice);
    readonly List<Step>[] phases = [[], [], [], [], []];
    readonly Dictionary<XObject, List<XfaInstance>> links = [];
    readonly HashSet<string> excluded = new(StringComparer.Ordinal);
    string runScripts = "both";
    bool configured;
    int count, bytes = 65536, visits = 500000;

    static bool Supported(string ns, string packet)
    {
        string prefix = "http://www.xfa.org/schema/" + packet + "/";
        return ns.StartsWith(prefix, StringComparison.Ordinal) && ns.EndsWith('/') &&
            Version.TryParse(ns[prefix.Length..^1], out var version) && version.Major > 0 &&
            version.Build == -1 && version <= new Version(3, 3) && ns == prefix + version + "/";
    }

    internal void Configure(XElement config)
    {
        if (configured || !Supported(config.Name.NamespaceName, "xci"))
            throw new InvalidDataException("Unsupported or duplicate XFA configuration.");
        configured = true;
        var ns = config.Name.Namespace;
        var profiles = config.Descendants(ns + "script").Take(2).ToArray();
        if (profiles.Length == 0) return;
        if (profiles.Length != 1) throw new InvalidDataException("Ambiguous XFA script configuration.");
        var profile = profiles[0];
        if (profile.Elements(ns + "runScripts").Skip(1).Any())
            throw new InvalidDataException("Duplicate XFA script policy.");
        runScripts = profile.Element(ns + "runScripts")?.Value.Trim() ?? "both";
        if (runScripts is not ("both" or "server" or "client" or "none"))
            throw new InvalidDataException("Invalid XFA script policy.");
        foreach (var list in profile.Elements(ns + "exclude"))
        {
            if (list.Value.Length > 4096) throw new InvalidDataException("XFA exclusion size limit.");
            foreach (string activity in list.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
                excluded.Add(activity);
        }
    }

    void Charge()
    {
        if (--visits < 0) throw new InvalidDataException("XFA opening event limit.");
        token.ThrowIfCancellationRequested();
    }

    internal bool Apply(XfaMerge merge)
    {
        if (runScripts == "none") return true;
        var ns = merge.Root.Source.Name.Namespace;
        if (!Supported(ns.NamespaceName, "xfa-template"))
            throw new InvalidDataException("Unsupported XFA script namespace.");
        var instances = new List<XfaInstance>();
        void Visit(XfaInstance item)
        {
            Charge();
            if (item.Source.Name.Namespace != ns || item.Private || item.Unresolved) return;
            instances.Add(item);
            foreach (var container in item.Source.Elements())
            {
                Charge();
                if (container.Name.Namespace != ns) continue;
                string activity = container.Name.LocalName;
                int phase;
                switch (activity)
                {
                    case "calculate": phase = item.IsField ? 0 : 1; break;
                    case "validate" when Attr(container, "scriptTest") != "disabled": phase = 2; break;
                    case "event" when Attr(container, "activity") == "initialize":
                        activity = "initialize";
                        phase = 3;
                        break;
                    case "breakBefore" or "breakAfter": phase = 4; break;
                    default: continue;
                }
                if (excluded.Contains(activity)) continue;
                var codes = container.Elements(ns + "script").Take(2).ToArray();
                if (codes.Length == 0) continue;
                var code = codes[0];
                // Expansion strips use and usehref. Check its unresolved marker
                // before considering any local fallback code on the same node.
                if (container.Annotation<XfaPrototypes.Unavailable>() != null ||
                    code.Annotation<XfaPrototypes.Unavailable>() != null ||
                    codes.Length != 1 || code.HasElements || Attr(code, "usehref") != "" ||
                    Attr(code, "use") != "" || Attr(container, "ref") is not ("" or "$") ||
                    Attr(container, "listen") == "refAndDescendents")
                    throw new InvalidDataException("Expected one local XFA script.");
                string runAt = Attr(code, "runAt") is { Length: >0 } at ? at : "client";
                if (runAt is not ("both" or "client" or "server")) throw new InvalidDataException("Invalid XFA run target.");
                if (runScripts != "both" && runAt != "both" && runAt != runScripts) continue;
                string type = Attr(code, "contentType") is { Length: >0 } mime ? mime : "application/x-formcalc";
                if (type.Length > 128 || ++count > 128) throw new InvalidDataException("XFA script count limit.");
                if (item.Target is { } target) links.TryAdd(target, []);
                phases[phase].Add(new(item, container, code, new(item.Path, item.Index, activity, type, runAt)));
            }
            foreach (var child in item.Children) Visit(child);
        }
        foreach (var child in merge.Root.Children) Visit(child);
        foreach (var master in merge.Masters.Values) Visit(master);
        // Draws and fields may share one dataset value through different bindings.
        foreach (var item in instances)
            if (item.Target is { } target && links.TryGetValue(target, out var group) && Scalar(item))
                group.Add(item);

        // XFA 3.3, p. 407. Perform value and property calculations, then
        // validation, depth-first initialization and finally layout decisions.
        foreach (var phase in phases)
            foreach (var step in phase)
            {
                Charge();
                if (!host.Allow(step.Notice)) return false;
                token.ThrowIfCancellationRequested();
                string program = step.Code.Value;
                if (program.Length > bytes || (bytes -= Encoding.UTF8.GetByteCount(program)) < 0)
                    throw new InvalidDataException("XFA opening script size limit.");
                var item = step.Item;
                string? current = Scalar(item) ? item.Initial : null;
                if (current?.Length > 4096 || item.Presence is not ("visible" or "hidden" or "invisible" or "inactive"))
                    throw new InvalidDataException("Invalid XFA opening state.");
                var reply = host.Run(new(step.Notice, program, current, item.Presence)) ??
                    throw new InvalidDataException("Missing XFA opening result.");
                token.ThrowIfCancellationRequested();
                Apply(step, reply);
            }
        foreach (var item in instances)
            item.Omitted = item.Parent?.Omitted == true || !item.DisplayVisible;
        return true;
    }

    static bool Scalar(XfaInstance item) => !item.Private && !item.Multi &&
        item.Source.Name.LocalName is "field" or "draw" &&
        item.Kind is not ("button" or "signature" or "imageEdit" or "passwordEdit") &&
        Value(item.Source)?.HasElements != true &&
        Value(item.Source)?.Name.LocalName is null or "text" or "integer" or "decimal" or
            "float" or "boolean" or "date" or "time" or "dateTime";

    void Apply(Step step, PdfXfaScriptResult result)
    {
        var item = step.Item;
        if (step.Notice.Activity is "breakBefore" or "breakAfter" or "validate")
        {
            if (result.Decision is not bool accepted || result.Value != null || result.Presence != null)
                throw new InvalidDataException("Expected a single Boolean XFA decision.");
            if (step.Notice.Activity == "validate")
            {
                if (!accepted && Attr(step.Owner, "scriptTest") == "error")
                    throw new InvalidDataException("An XFA opening validation rejected the value.");
                if (!accepted) warnings.Add("An XFA opening validation reported a warning.");
            }
            else if (accepted) (item.EnabledBreaks ??= []).Add(step.Owner);
            return;
        }
        if (result.Decision != null || result.Presence is not (null or "visible" or "hidden" or "invisible" or "inactive"))
            throw new InvalidDataException("Invalid XFA opening update.");
        if (result.Presence != null) item.DisplayPresence = result.Presence;
        if (result.Value is not { } text) return;
        if (!Scalar(item) || text.Length > 4096) throw new InvalidDataException("Invalid XFA scalar update.");
        PdfDocument.ValidateXfaScalar(item, text);
        item.Bound = text;
        if (item.Target != null && links.TryGetValue(item.Target, out var linked))
            foreach (var alias in linked)
            {
                Charge();
                if (alias == item) continue;
                PdfDocument.ValidateXfaScalar(alias, text);
                alias.Bound = text;
            }
    }
}
