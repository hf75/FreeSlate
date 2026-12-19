using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // ISO 32000-2, 14.7.3-4 and 14.8.6. A missing namespace uses
        // the global role map. An explicit namespace uses its own role map.
        (string Role, string Namespace) MapRole(string source, Dict? ns)
        {
            string role = source;
            HashSet<(Dict?, string)>? path = null;
            (string Role,string Space)? recognized = null;
            while (true)
            {
                var roles = ns == null ? roleMap : file.Dictionary(ns.Get("RoleMapNS"));
                if (file.Resolve(roles?.Get(role)) is not { } target) break;
                Charge();
                path ??= [];
                // The authored name is always mapped first. A known target
                // resolves legacy mapping and provides a fallback when a
                // transitive PDF 2.0 chain returns to an earlier association.
                if (path.Count != 0)
                {
                    string space = ns == null ? PdfStructureElement.DefaultNamespace : Decode(ns.Get("NS"));
                    if (KnownRole(role,space))
                    {
                        if (!modern) return (role,space);
                        recognized ??= (role,space);
                    }
                }
                if (!path.Add((ns, role)))
                {
                    // 14.7.3 permits bidirectional associations. Only a
                    // tagged mapping with no standard endpoint is an error.
                    if (recognized is { } known) return known;
                    if (doc.IsTagged) Error("structure.roleCycle","No standard role in this role mapping cycle.","14.7.3");
                    break;
                }
                if (target is string name)
                {
                    role = name;
                    ns = null;
                }
                else if (ns != null && target is object?[] { Length: 2 } pair &&
                         file.Resolve(pair[0]) is string mapped && file.Dictionary(pair[1]) is { } targetNs)
                {
                    role = mapped;
                    ns = targetNs;
                }
                else
                {
                    Error("structure.roleMap", "Invalid role mapping target.", "14.7.3");
                    break;
                }
            }
            return (role, ns == null ? PdfStructureElement.DefaultNamespace : Decode(ns.Get("NS")));
        }

        // ISO 32000-2, 14.7.6. Read C first, then A. Later values replace
        // earlier values only within the same attribute owner and namespace.
        (IReadOnlyList<PdfAttributeClass> Classes, IReadOnlyList<PdfStructureAttribute> Items, bool PrintOwner,
            IReadOnlyList<PdfStructureProperty> Properties) Attributes(Dict element,bool form,int currentRevision)
        {
            var a = file.Resolve(element.Get("A"));
            var c = file.Resolve(element.Get("C"));
            if (a == null && c == null) return ([], [], false, []);
            if (a is object?[] {Length:0}) Error("structure.emptyAttributes","A cannot be an empty attribute array.",
                modern ? "14.7.6.1" : "14.7.5.1");
            IReadOnlyList<PdfStructureProperty> properties=[];
            bool explicitOwner = false;
            var classes = new List<PdfAttributeClass>();
            var merged = new Dictionary<(string Owner, string? Namespace, string Name), PdfStructureAttribute>();

            void Add(object? item, string? cls, int revision)
            {
                Charge();
                if (file.Dictionary(item) is not { } attribute || file.Resolve(attribute.Get("O")) is not string owner)
                {
                    Error("structure.owner", "Attribute object requires an O name.", modern ? "14.7.6.1" : "14.7.5.1");
                    return;
                }
                string sourceOwner = owner;
                string? sourceNamespace = AttributeNamespace(attribute,owner);
                owner = AttributeOwner(owner,sourceNamespace);
                string? ns = owner=="NSO" ? sourceNamespace : null;
                if (owner == "PrintField") explicitOwner = true;
                if (file.Validating)
                {
                    CheckPrintAttributes(form,owner,attribute);
                    CheckAttributeObject(attribute,sourceOwner);
                }
                if (owner=="UserProperties" && file.Resolve(attribute.Get("P"))!=null)
                    properties=UserProperties(attribute);
                foreach (var (key, raw) in attribute)
                {
                    if (key == "O" || modern && key == "NS" ||
                        attribute.Stream != null && key is "Length" or "Filter" or "DecodeParms" or
                            "F" or "FFilter" or "FDecodeParms" or "DL") continue;
                    if (file.Resolve(raw) is not { } value) continue;
                    // IDs are byte strings, never decoded through a text
                    // encoding. Use the same lossless representation as IdHex.
                    object? payload;
                    if (key == "Headers" && value is object?[] ids && owner != "UserProperties")
                    {
                        Charge(ids.Length);
                        payload = ids.Select(id => file.Resolve(id) is byte[] data ? Identifier(data) : null).ToArray();
                    }
                    else if (key=="ContinuedFrom" && value is byte[] bytes && owner != "UserProperties")
                        payload = Identifier(bytes);
                    else payload = AttributeValue(value,0);
                    merged[(owner, ns, key)] = new(owner, ns, key, payload, cls, revision)
                        { SourceOwner = sourceOwner, SourceNamespace = sourceNamespace,
                          NameValue = value is string, Current = revision==currentRevision };
                }
            }

            void ResolveList(object? raw, bool fromClass)
            {
                if (raw == null) return;
                object?[] list = raw as object?[] ?? [raw];
                Charge(list.Length);
                for (int i = 0; i < list.Length; i++)
                {
                    var current = file.Resolve(list[i]);
                    int revision = 0;
                    // Preserve the parsed number object. Reboxing an integral
                    // real would erase the distinction between 1 and 1.0.
                    object? next=i+1<list.Length ? file.Resolve(list[i+1]) : null;
                    if (next is double)
                    {
                        if (Natural(next) is not int r) Error("structure.revision", "Invalid attribute revision.", modern ? "14.7.6.3" : "14.7.5.3");
                        else revision = r;
                        i++;
                    }
                    if (!fromClass) Add(current, null, revision);
                    else if (current is string name)
                    {
                        classes.Add(new(name,revision));
                        // A missing class denotes the empty set of attributes.
                        var group = file.Resolve(classMap?.Get(name));
                        if (group is object?[] items)
                            foreach (var item in items) Add(item, name, revision);
                        else if (group != null) Add(group, name, revision);
                    }
                    else Error("structure.class", "C must identify attribute classes by name.", modern ? "14.7.6.2" : "14.7.5.2");
                }
            }
            ResolveList(c, true);
            ResolveList(a, false);
            return (classes.AsReadOnly(), merged.Values.ToArray(),explicitOwner,properties);
        }

        // Preserve scalar, array and dictionary data (including UserProperties)
        // without exposing internal PDF objects or expanding stream payloads.
        readonly HashSet<object> visiting = new(ReferenceEqualityComparer.Instance);
        object? AttributeValue(object? raw, int depth)
        {
            Charge();
            var value = file.Resolve(raw);
            if (value is byte[] bytes) return Decode(bytes);
            if (value is double or bool or string) return value;
            if (value is not (Dict or object?[]) || value is Dict { Stream: not null }) return null;
            if (depth >= 16 || !visiting.Add(value)) return null;
            try
            {
                if (value is object?[] items)
                {
                    Charge(items.Length);
                    return items.Select(item => AttributeValue(item, depth + 1)).ToArray();
                }
                var dictionary = (Dict)value;
                Charge(dictionary.Count);
                return dictionary.ToDictionary(item => item.Key, item => AttributeValue(item.Value, depth + 1), StringComparer.Ordinal);
            }
            finally { visiting.Remove(value); }
        }
    }
}
