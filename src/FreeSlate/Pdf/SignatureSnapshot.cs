using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal object? TrailerEntry(string name) => trailer.Get(name);

        // Physical object addresses are not identities. Use references including
        // their generation, irrespective of object streams and xref representation.
        internal IEnumerable<Reference> IndexedReferences()
        {
            foreach (var (id, location) in index)
                if (id > 0 && location.Offset >= 0) yield return new Reference(id, location.Generation);
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // Compare parsed values at each save. Hash a dependency independently
        // in each role, e.g. a form appearance reused by the page content stream
        // remains protected as page content even when the field is editable.
        sealed class SnapshotBudget(CancellationToken cancellation)
        {
            int nodes = 4_000_000;
            long bytes = 512L << 20;
            internal void Visit(int depth, long size = 0)
            {
                cancellation.ThrowIfCancellationRequested();
                if (depth > 96 || --nodes < 0 || (bytes -= size) < 0)
                    throw new InvalidDataException("Signature comparison limit.");
            }
        }

        sealed record FieldState(int Id, string Structure, string Value, string Appearance, bool Terminal,
            bool IsSignature, bool Signed, bool IsTimestamp, bool SafeAddition, bool CanFill, bool ReadOnly);
        sealed record PageState(int Id, string Value, string Spawn, List<int> Annotations);
        sealed record AnnotationState(int Page, string Value);

        sealed class SignedState
        {
            internal string Protected = "", Form = "", Dss = "", Metadata = "";
            internal int SignatureFlags;
            internal readonly List<int> FieldRoots = [];
            internal bool ValidDss;
            internal readonly HashSet<string> Evidence = [];
            internal readonly Dictionary<string, FieldState> Fields = new(StringComparer.Ordinal);
            internal readonly Dictionary<int, AnnotationState> Annotations = [];
            internal readonly Dictionary<string, string> Attachments = [];
            internal readonly Dictionary<int, string> Orphans = [];
            internal readonly HashSet<string> Templates = [];
            internal readonly Dictionary<int, string> Containers = [];
            internal readonly List<PageState> Pages = [];
            internal readonly Dictionary<string, string> Signatures = [];
        }

        sealed class SnapshotReader(PdfDocument doc, SnapshotBudget budget)
        {
            readonly PdfFile file = doc.file;
            readonly SignedState result = new();
            readonly HashSet<Reference> visited = [];
            readonly HashSet<Dict> widgets = [];
            readonly Dictionary<Dict, List<int>> widgetPages = [];
            readonly HashSet<int> pageIds = [];

            static Dict Except(Dict? source, params string[] skip)
            {
                Dict result = new();
                if (source != null)
                    foreach (var (key, value) in source)
                        if (!skip.Contains(key)) result.Add(key, value);
                return result;
            }

            // The token kind and length make dictionary keys, numbers, arrays,
            // names and byte strings distinct even when their spelling coincides.
            string Digest(params object?[] values)
            {
                using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                HashSet<Reference> seen = [];
                void Number(byte tag, long value)
                {
                    Span<byte> data = stackalloc byte[9];
                    data[0] = tag;
                    BinaryPrimitives.WriteInt64BigEndian(data[1..], value);
                    hash.AppendData(data);
                }
                void Bytes(byte tag, byte[] bytes)
                {
                    budget.Visit(0, bytes.Length);
                    Number(tag, bytes.Length);
                    hash.AppendData(bytes);
                }
                void Write(object? value, int depth, bool pointer = false)
                {
                    budget.Visit(depth);
                    switch (value)
                    {
                        case null: Number(0, 0); break;
                        case bool flag: Number(1, flag ? 1 : 0); break;
                        case double n: Number(2, BitConverter.DoubleToInt64Bits(n)); break;
                        case string name: Bytes(3, Encoding.UTF8.GetBytes(name)); break;
                        case byte[] content: Bytes(4, content); break;
                        case Reference r:
                            Number(5, ((long)r.Id << 32) | (uint)r.Generation);
                            visited.Add(r);
                            if (pointer || !seen.Add(r)) break;
                            Write(file.Resolve(r), depth + 1);
                            break;
                        case object?[] array:
                            Number(6, array.Length);
                            foreach (var item in array) Write(item, depth + 1, pointer);
                            break;
                        case Dict d:
                            Number(7, d.Count);
                            foreach (var key in d.Keys.Order(StringComparer.Ordinal))
                            {
                                Write(key, depth + 1);
                                var raw = d[key];
                                // A destination, structure element or annotation may point
                                // back at a page. That page has its own comparison below.
                                bool back = raw is Reference link && (
                                    key == "Data" && d.Get("TransformMethod") != null && link.Id == file.Catalog.Number ||
                                    key is "P" or "Pg" or "Parent" && pageIds.Contains(link.Id));
                                Write(raw, depth + 1, back);
                            }
                            if (d.Stream != null) Bytes(8, d.Stream);
                            else Number(9, 0);
                            break;
                        case int i: Number(10, i); break;
                        case Pointer p: Write(p.Value, depth + 1, true); break;
                        default: throw new InvalidDataException("Unexpected signed object value.");
                    }
                }
                Write(values, 0);
                return Convert.ToHexString(hash.GetHashAndReset());
            }

            sealed record Pointer(object? Value);
            static int Id(Dict d) => d.Number ?? throw new InvalidDataException("Missing object identity in signed document.");

            internal SignedState Read()
            {
                _ = doc.DisplayFields;
                var catalog = file.Catalog;
                var form = file.Dictionary(catalog.Get("AcroForm"));
                var names = file.Dictionary(catalog.Get("Names"));
                var pages = file.Dictionary(catalog.Get("Pages")) ?? throw new InvalidDataException("Missing page tree.");
                foreach (var page in doc.pages)
                    if (!pageIds.Add(Id(page.Page))) throw new InvalidDataException("Nonunique signed page.");
                foreach (var item in doc.bindings.Values)
                {
                    if (item == null) throw new InvalidDataException("Ambiguous signed field.");
                    foreach (var widget in item.Widgets)
                        if (file.Name(widget.Get("Subtype")) == "Widget") widgets.Add(widget);
                }
                result.Protected = Digest(new Pointer(file.TrailerEntry("Root")), file.TrailerEntry("Encrypt"),
                    file.Array(file.TrailerEntry("ID")).FirstOrDefault(), Except(file.Info, "ModDate"),
                    Except(catalog, "AcroForm", "DSS", "Pages", "Names"), Except(names, "EmbeddedFiles"),
                    new Pointer(catalog.Get("Pages")));
                result.Metadata = Digest(file.Info?.Get("ModDate"), form?.Get("NeedAppearances"));
                result.Form = Digest(Except(form, "Fields", "SigFlags", "NeedAppearances"));
                result.SignatureFlags = (int)file.Num(form?.Get("SigFlags"));
                foreach (var root in file.Array(form?.Get("Fields")))
                {
                    budget.Visit(0);
                    if (root is not Reference r) throw new InvalidDataException("A signed field needs an indirect identity.");
                    result.FieldRoots.Add(r.Id);
                }
                result.Dss = Digest(catalog.Get("DSS"));
                var dss = doc.DocumentSecurityStore;
                result.ValidDss = dss is { Findings.Count: 0 } && file.Dictionary(catalog.Get("DSS")) is { } store &&
                    store.Keys.All(k => k is "Type" or "VRI" or "Certs" or "OCSPs" or "CRLs");
                if (dss != null)
                    foreach (var item in dss.Items) result.Evidence.Add(item.Kind + item.Sha256);
                foreach (var signature in doc.Signatures)
                {
                    budget.Visit(0);
                    var d = doc.signatures[result.Signatures.Count];
                    var fingerprint = Digest(d);
                    if (!result.Signatures.TryAdd(fingerprint, signature.Field))
                        throw new InvalidDataException("Ambiguous signature dictionary.");
                }
                if (names != null)
                {
                    NameTree(names.Get("Templates"), true);
                    NameTree(names.Get("EmbeddedFiles"), false);
                }
                Containers(pages);
                foreach (var p in doc.pages) Page(p.Page);
                foreach (var (field, name) in doc.fieldNames) Field(field, name);

                // An incremental update may introduce an object outside every
                // reachable graph. Do not silently classify it as form filling.
                foreach (var r in file.IndexedReferences())
                {
                    budget.Visit(0);
                    if (visited.Contains(r)) continue;
                    var item = file.Resolve(r);
                    if (item is Dict d && (d.Get("Type") is "ObjStm" or "XRef" ||
                        d == form || d == names || d == file.Info || d == catalog || widgets.Contains(d) ||
                        doc.fieldNames.ContainsKey(d) || pageIds.Contains(r.Id) || result.Containers.ContainsKey(r.Id) ||
                        result.Annotations.ContainsKey(r.Id) || doc.signatures.Contains(d))) continue;
                    if (file.ObjectRevision(r.Id) == doc.Revisions.Count) result.Orphans.Add(r.Id, Digest(r));
                }
                return result;
            }

            void NameTree(object? raw, bool templates)
            {
                foreach (var step in file.LookupNodes(raw,static (_,_)=>throw new InvalidDataException("Invalid signed name tree."),indirect:true))
                {
                    budget.Visit(0);
                    if (step.Raw is Reference r) visited.Add(r);
                    var node = step.Node;
                    var entries = file.Array(node.Get("Names"));
                    if (entries.Length % 2 != 0) throw new InvalidDataException("Truncated signed name tree.");
                    for (int i = 0; i < entries.Length; i += 2)
                    {
                        budget.Visit(0);
                        if (file.Resolve(entries[i]) is not byte[] key)
                            throw new InvalidDataException("Missing name in signed name tree.");
                        var value = entries[i+1];
                        if (templates)
                        {
                            if (file.Dictionary(value) is { Stream: null } d &&
                                file.Name(d.Get("Type")) == "Template" && d.Get("Parent") == null)
                                result.Templates.Add(Spawn(d));
                        }
                        else if (!result.Attachments.TryAdd(Digest(key), Digest(value)))
                            throw new InvalidDataException("Duplicate signed attachment name.");
                    }
                }
            }

            void Containers(Dict root)
            {
                int count = 0;
                int Enter(object? item, Dict d, Dict? parent, object?[]? kids, int first)
                {
                    budget.Visit(0);
                    if (parent != null && file.Dictionary(d.Get("Parent")) != parent)
                        throw new InvalidDataException("Invalid page parent.");
                    if (kids == null)
                    {
                        if (parent == null || file.Name(d.Get("Type")) != "Page")
                            throw new InvalidDataException("Invalid signed page node.");
                        count++;
                    }
                    else if (file.Name(d.Get("Type")) != "Pages" || file.Resolve(d.Get("Kids")) is not object?[] ||
                        !result.Containers.TryAdd(Id(d), Digest(Except(d, "Count", "Parent", "Kids"),
                            new Pointer(d.Get("Parent")))))
                        throw new InvalidDataException("Invalid signed page tree.");
                    return count;
                }
                void Leave(Dict d, int first)
                {
                    if (count - first != file.Num(d.Get("Count")))
                        throw new InvalidDataException("Incorrect signed page count.");
                }
                file.WalkPageTree(root,0,Enter,Leave);
            }

            string Spawn(Dict d) => Digest(Except(d, "Type", "Parent"));
            void Page(Dict page)
            {
                budget.Visit(0);
                int number = Id(page);
                List<int> annotations = [];
                if (page.Get("Annots") is Reference reference) visited.Add(reference);
                foreach (var item in file.Array(page.Get("Annots")))
                {
                    budget.Visit(0);
                    var ann = file.Dictionary(item) ?? throw new InvalidDataException("Missing signed annotation.");
                    if (widgets.Contains(ann))
                    {
                        if (!widgetPages.TryGetValue(ann, out var locations)) widgetPages.Add(ann, locations = []);
                        locations.Add(number);
                        continue;
                    }
                    if (file.Name(ann.Get("Subtype")) == "Widget")
                        throw new InvalidDataException("Orphan signature widget.");
                    var hash = Digest(ann);
                    if (!result.Annotations.TryAdd(Id(ann), new(number, hash)))
                        throw new InvalidDataException("Duplicate signed annotation.");
                    annotations.Add(Id(ann));
                }
                result.Pages.Add(new(number, Digest(Except(page, "Parent", "Annots"), new Pointer(page.Get("Parent"))),
                    result.Templates.Count == 0 ? "" : Spawn(page), annotations));
            }

            void Field(Dict field, string name)
            {
                budget.Visit(0);
                var binding = doc.bindings.GetValueOrDefault(name);
                bool terminal = binding != null;
                var type = binding?.Field.Type;
                bool signature = type == "Sig";
                object? Inherited(string key) => file.FieldAttribute(field, key, () => budget.Visit(0));
                var signedValue = signature ? Inherited("V") : null;
                bool signed = signedValue != null;
                var sig = signedValue as Dict;
                bool stamp = sig != null && file.Name(sig.Get("SubFilter")) == "ETSI.RFC3161";
                bool safe = false;
                if (sig != null)
                {
                    int i = doc.signatures.IndexOf(sig);
                    safe = i >= 0 && doc.Signatures[i] is { Integrity: "Match" } record &&
                        record.CoveredRevision == doc.Revisions.Count &&
                        (!stamp || file.Name(sig.Get("Type")) == "DocTimeStamp" && sig.Get("Reference") == null);
                }
                List<object?> structure = [], values = [], appearance = [];
                void Add(Dict item)
                {
                    budget.Visit(0);
                    int flags = (int)file.Num(item.Get("Ff"));
                    structure.Add(Except(item, "Parent", "Kids", "V", "I", "RV", "AS", "AP", "M", "Ff"));
                    structure.Add(new Pointer(item.Get("Parent")));
                    structure.Add(new Pointer(item.Get("Kids")));
                    structure.Add(flags & ~1);
                    structure.Add(Id(item));
                    if (widgetPages.TryGetValue(item, out var locations))
                        structure.Add(locations.Cast<object>().ToArray());
                    values.Add(item.Get("V"));
                    values.Add(item.Get("I"));
                    values.Add(item.Get("RV"));
                    appearance.Add(item.Get("AS"));
                    appearance.Add(item.Get("AP"));
                    appearance.Add(item.Get("M"));
                    if (item.Get("A") != null || item.Get("AA") != null || item.Get("XFA") != null ||
                        stamp && (item.Get("AP") != null || file.Numbers(item.Get("Rect")).Any(n => n != 0))) safe = false;
                }
                if (binding != null && binding.Owner != field)
                {
                    if (binding.Repeated?.Contains(field) != true) throw new InvalidDataException("Ambiguous signed field hierarchy.");
                    return;
                }
                Add(field);
                if (binding != null)
                {
                    foreach (var other in binding.Owners.Skip(1)) Add(other);
                    foreach (var widget in binding.Widgets)
                        if (widget != field && binding.Repeated?.Contains(widget) != true) Add(widget);
                }
                var state = new FieldState(Id(field), Digest(structure.ToArray()), Digest(values.ToArray()),
                    Digest(appearance.ToArray()), terminal, signature, signed, stamp, safe,
                    binding != null && CanFill(binding.Field), ((int)file.Num(Inherited("Ff")) & 1) != 0);
                if (name.Length == 0 || !result.Fields.TryAdd(name, state))
                    throw new InvalidDataException("Missing or repeated signed field name.");
            }
        }
    }
}
