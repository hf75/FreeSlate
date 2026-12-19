namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 8.11. Check all configurations, including ones never activated in
    // this session. A hidden branch or short-circuit must not hide a bad VE.
    sealed class OptionalContentChecks(PdfFile file, CancellationToken token)
    {
        readonly HashSet<Dict> groups = [], checkedMemberships = [], configurations = [];
        int remaining = 1_000_000;
        bool haveProperties;
        void Charge(int count = 1)
        {
            token.ThrowIfCancellationRequested();
            if ((remaining -= count) < 0) throw new InvalidDataException("PDF optional content validation limit.");
        }
        object? Get(Dict d, string key) => file.Resolve(d.Get(key));
        void Error(Dict d, string key, string reason, string clause = "8.11.4.3") =>
            file.ContentViolation(clause, "oc." + key, reason, d.Number);
        bool Names(object? item)
        {
            if (item is not object?[] values) return false;
            Charge(values.Length);
            return values.All(x => file.Resolve(x) is string);
        }
        bool Intent(object? value,bool config=false)
        {
            if (value == null) return true;
            if (value is string name) return file.ValidIntentName(name,config);
            if (value is not object?[] items) return false;
            Charge(items.Length);
            return items.All(x=>file.Resolve(x) is string intent && file.ValidIntentName(intent,config));
        }

        public void Catalog()
        {
            if (Get(file.Catalog, "OCProperties") is not { } entry) return;
            if (entry is not Dict { Stream: null } props)
            {
                Error(file.Catalog, "properties", "OCProperties must be a dictionary.", "8.11.4.2");
                return;
            }
            haveProperties = true;
            if (Get(props, "OCGs") is not object?[] list)
                Error(props, "groups", "OCGs requires an array of indirect OCG references.", "8.11.4.2");
            else foreach (var raw in list)
            {
                Charge();
                if (file.Resolve(raw) is not { } value) continue;
                if (raw is not Reference || value is not Dict { Stream: null } group || Get(group, "Type") is not "OCG")
                {
                    Error(props, "group", "Expected an indirect OCG dictionary.", "8.11.4.2");
                    continue;
                }
                if (!groups.Add(group)) continue;
                if (Get(group, "Name") is not byte[] label || !Intent(Get(group, "Intent")))
                    Error(group, "definition", "A group requires a text Name and a valid intent.", "8.11.2.1");
                else file.CheckedText(label,owner:group.Number);
                if (file.Version=="2.0" && file.Resolve(file.Dictionary(group.Get("Usage"))?.Get("CreatorInfo")) == null &&
                    (Get(group,"Intent") is "Design" ||
                     Get(group,"Intent") is object?[] intents && intents.Any(x=>file.Resolve(x) is "Design")))
                    file.Diagnostics?.Advise("LayerCreator","Design groups should declare their creator and subtype.",group.Number,"8.11.4.4");
                if (Get(group, "Usage") is Dict { Stream: null } usage) Usage(usage);
                else if (Get(group, "Usage") != null) Error(group, "usage", "Usage must be a dictionary.", "8.11.4.4");
            }
            if (Get(props, "D") is Dict { Stream: null } primary) Config(primary, true);
            else Error(props, "default", "A default configuration dictionary is required.", "8.11.4.2");
            if (Get(props, "Configs") is object?[] configs)
                foreach (var raw in configs)
                {
                    Charge();
                    if (file.Resolve(raw) is Dict { Stream: null } config) Config(config, false);
                    else Error(props, "configs", "Expected configuration dictionaries.", "8.11.4.2");
                }
            else if (Get(props, "Configs") != null) Error(props, "configs", "Configs must be an array.", "8.11.4.2");
        }

        public void Group(Dict group)
        {
            if (haveProperties && !groups.Contains(group) && unlisted.Add(group))
                Error(group,"unlisted","An optional content group must be registered in OCProperties/OCGs.","8.11.4.2");
        }
        readonly HashSet<Dict> unlisted = [];

        bool Member(object? value) => value is Dict d && groups.Contains(d);
        bool Members(object? value)
        {
            if (value == null) return true;
            if (value is not object?[] members) return false;
            Charge(members.Length);
            return members.All(raw => file.Resolve(raw) is not { } item || Member(item));
        }

        void Config(Dict d, bool primary)
        {
            if (!configurations.Add(d)) return;
            var state = Get(d, "BaseState");
            if (state is not (null or "ON" or "OFF" or "Unchanged") || primary && state is not (null or "ON"))
                Error(d, "base", "BaseState must be ON, OFF or Unchanged. Only ON is valid in D.");
            var intent = Get(d, "Intent");
            if (!Intent(intent,true) || primary && intent is not (null or "View") &&
                !(intent is object?[] { Length: 1 } names && file.Resolve(names[0]) is "View"))
                Error(d, "intent", "Expected intent names. The default configuration uses View.");
            if (Get(d, "Name") is not (null or byte[]) || Get(d, "Creator") is not (null or byte[]))
                Error(d, "text", "Configuration names and creator values must be text strings.");
            if (Get(d, "ListMode") is not (null or "AllPages" or "VisiblePages"))
                Error(d, "listMode", "ListMode must be AllPages or VisiblePages.");
            foreach (var key in new[] { "ON", "OFF", "Locked" })
                if (!Members(Get(d, key))) Error(d, "members", $"{key} requires an array of document groups.");
            // ISO 32000-2 Table 99 forbids a group appearing in both
            // lists. An unknown or deleted reference represents no group.
            if (file.Version=="2.0" && Get(d,"ON") is object?[] on && Get(d,"OFF") is object?[] off)
            {
                var enabled = on.Select(file.Dictionary).OfType<Dict>().Where(groups.Contains).ToHashSet();
                if (off.Select(file.Dictionary).OfType<Dict>().Any(enabled.Contains))
                    Error(d,"conflict","An optional content group occurs in both ON and OFF.");
            }
            if (Get(d, "RBGroups") is object?[] rows)
                foreach (var raw in rows)
                {
                    Charge();
                    if (file.Resolve(raw) is not object?[] { Length: > 0 } row || !Members(row))
                        Error(d, "radio", "Each radio group requires a nonempty array of document groups.");
                }
            else if (Get(d, "RBGroups") != null) Error(d, "radio", "RBGroups must be an array.");
            if (Get(d, "Order") is { } order &&
                (order is not object?[] root || !file.WalkLayerOrder(root,(g,_)=>Member(g),
                    (title,_)=>file.CheckedText(title,owner:d.Number),()=>{},Charge)))
                Error(d, "order", "Order must be an acyclic array of optional groups and nested arrays.");
            if (Get(d, "AS") is object?[] rules)
                foreach (var raw in rules)
                {
                    Charge();
                    if (file.Resolve(raw) is not Dict { Stream: null } rule ||
                        Get(rule, "Event") is not ("View" or "Print" or "Export") ||
                        !Members(Get(rule, "OCGs")) || !Names(Get(rule, "Category")))
                        Error(d, "application", "Invalid usage application event, category or group list.", "8.11.4.4");
                }
            else if (Get(d, "AS") != null) Error(d, "application", "AS must be an array.");
        }

        bool UsageNames(object? value,Dict owner)
        {
            if (value is byte[] name)
            {
                file.CheckedText(name,owner:owner.Number);
                return true;
            }
            if (value is not object?[] { Length:>0 } names) return false;
            Charge(names.Length);
            foreach (var raw in names)
            {
                if (file.Resolve(raw) is not byte[] text) return false;
                file.CheckedText(text,owner:owner.Number);
            }
            return true;
        }

        void Usage(Dict d)
        {
            foreach (var key in new[] { "CreatorInfo", "Language", "Export", "Zoom", "Print", "View", "User", "PageElement" })
            {
                if (Get(d, key) is not { } entry) continue;
                bool valid = entry is Dict { Stream: null } u && key switch
                {
                    "CreatorInfo" => Get(u, "Creator") is byte[] creator && UsageNames(creator,u) &&
                        Get(u, "Subtype") is string,
                    "Language" => Get(u, "Lang") is byte[] lang && Get(u, "Preferred") is null or "ON" or "OFF" &&
                        (file.CheckedText(lang,owner:d.Number) is not {Length:>0} tag || PdfLanguage.Valid(tag)),
                    "Zoom" => (Get(u, "min") != null || Get(u, "max") != null) &&
                        Get(u, "min") is null or double && Get(u, "max") is null or double,
                    "Print" => Get(u, "PrintState") is null or "ON" or "OFF" && Get(u, "Subtype") is null or string,
                    "View" or "Export" => Get(u, key + "State") is "ON" or "OFF",
                    "User" => Get(u, "Type") is "Ind" or "Ttl" or "Org" && UsageNames(Get(u, "Name"),u),
                    _ => Get(u, "Subtype") is "HF" or "FG" or "BG" or "L"
                };
                if (!valid) Error(d, "usage", $"Invalid {key} usage dictionary.", "8.11.4.4");
            }
        }

        public void External(Dict d,bool annotation=false)
        {
            if (Get(d, "OC") is not { } value || Member(value)) return;
            if (value is Dict { Stream: null } membership && Get(membership, "Type") is "OCMD")
                Membership(membership);
            else Error(d, annotation ? "annotation" : "xobject", "OC must identify a document group or membership dictionary.",
                "8.11.3.3");
        }

        public void Membership(Dict d)
        {
            if (remaining < 0 || !checkedMemberships.Add(d)) return;
            Charge();
            if (Get(d, "P") is not (null or "AllOn" or "AnyOn" or "AnyOff" or "AllOff"))
                Error(d, "policy", "Invalid optional content membership policy.", "8.11.2.2");
            if (Get(d, "OCGs") is { } members && !Member(members) && !Members(members))
                Error(d, "membership", "Expected a document group or array of groups.", "8.11.2.2");
            if (Get(d, "VE") is { } expression)
            {
                if (!file.TryLayerExpression(expression,Member,_=>true,Charge,out _))
                    Error(d, "expression", "Invalid visibility expression, group or operator arity.", "8.11.2.2");
                else if (Get(d,"OCGs") == null || Get(d,"P") == null)
                    file.Diagnostics?.Advise("LayerExpressionFallback","Consider supplying OCGs and P for readers without expression support.",d.Number,"8.11.2.2");
            }
        }

    }
}
