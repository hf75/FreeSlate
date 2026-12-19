using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    readonly record struct Component(Dict Owner, int? Number, string Path, string Role, int? Page);

    // Breadth first, with pages seeded in file order. Follow each container once
    // even in cyclic structure trees. Resource name maps are not content owners:
    // a font, property or image may legitimately be named /Metadata.
    IEnumerable<Component> ComponentDictionaries(CancellationToken token)
    {
        var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var pending = new Queue<(object Node, int? Number, string Path, string Role, int? Page)>();
        // An extension may also point at a standard, untyped action or a
        // resource map. Give defined positions priority over incidental paths,
        // independently of dictionary key order. Preserve breadth within a role.
        var deferred = new Queue<(object Node, int? Number, string Path, string Role, int? Page)>();
        var unknown = new HashSet<object>(ReferenceEqualityComparer.Instance);
        int work = 8_000_000;
        long chars = 64 * 1024 * 1024;
        void Add(object? raw, int? number, string parent, string edge, string role, int? page)
        {
            if (--work < 0) throw new InvalidDataException("PDF component reference limit.");
            if (raw is not (Reference or Dict or object?[])) return;
            var target = file.Resolve(raw);
            if (target is not (Dict or object?[]) || seen.Contains(target)) return;
            if (role.Length == 0)
            {
                if (!unknown.Add(target)) return;
            }
            else seen.Add(target);
            if (pending.Count + deferred.Count > 500000) throw new InvalidDataException("PDF component queue limit.");
            if (raw is Reference r)
            {
                number = r.Id;
                parent = "";
            }
            else if (target is Dict { Number: int id })
            {
                number = id;
                parent = "";
            }
            else
            {
                if ((chars -= parent.Length + 1 + 2L * edge.Length) < 0)
                    throw new InvalidDataException("PDF component path limit.");
                parent += "/" + edge.Replace("~", "~0").Replace("/", "~1");
            }
            (role.Length == 0 ? deferred : pending).Enqueue((target, number, parent, role, page));
        }
        Add(file.Catalog, null, "", "", "Catalog", null);
        for (int p = 0; p < pages.Count; p++) Add(pages[p].Page, null, "", "", "Page", p + 1);
        while (pending.Count != 0 || deferred.Count != 0)
        {
            if (!pending.TryDequeue(out var visit))
            {
                visit = deferred.Dequeue();
                if (!seen.Add(visit.Node)) continue;
            }
            token.ThrowIfCancellationRequested();
            var (node, number, path, role, page) = visit;
            if (node is object?[] items)
            {
                for (int i = 0; i < items.Length; i++)
                    if (items[i] is Reference or Dict or object?[])
                        Add(items[i], number, path, i.ToString(System.Globalization.CultureInfo.InvariantCulture), role, page);
                continue;
            }
            var owner = (Dict)node;
            bool table = role is "ResourceNames" or "PropertyNames" or "DictionaryKeys" or "Appearances" or "Actions" or "OPI";
            if (!table) yield return new(owner, number, path, role, page);
            foreach (var (key, child) in owner)
            {
                if (child is not (Reference or Dict or object?[])) continue;
                string next = role switch
                {
                    "Resources" when key == "Properties" => "PropertyNames",
                    "Resources" when key is "XObject" or "ColorSpace" or "ExtGState" or "Font" or
                        "Shading" or "Pattern" => "ResourceNames",
                    "PropertyNames" => "MarkedContentProperty",
                    "Appearances" => file.Dictionary(child) is { Stream: null } ? "DictionaryKeys" : "",
                    "ResourceNames" => "Resource",
                    "DictionaryKeys" => "",
                    "OPI" when key is "1.3" or "2.0" => "OPIProxy",
                    "Actions" => "Action",
                    "Catalog" when key == "Pages" => "Pages",
                    "Catalog" when key == "Threads" => "Thread",
                    "Thread" when key == "I" => "DictionaryKeys",
                    "Pages" when key == "Kids" => "Pages",
                    "Catalog" when key == "StructTreeRoot" => "Structure",
                    "Structure" or "StructureElement" when key == "K" => "StructureElement",
                    "Catalog" when key == "DPartRoot" => "PartRoot",
                    "PartRoot" when key == "DPartRootNode" => "DocumentPart",
                    "DocumentPart" when key == "DParts" => "DocumentPart",
                    "Catalog" when key == "OpenAction" => "Action",
                    "Action" when key == "Next" => "Action",
                    "FileTree" or "AssetTree" or "RenditionTree" or "PresentationTree" or "SlideResources"
                        when key == "Kids" => role,
                    "RenditionTree" when key == "Names" => "Rendition",
                    "Names" when key == "Renditions" => "RenditionTree",
                    "Names" when key == "AlternatePresentations" => "PresentationTree",
                    "PresentationTree" when key == "Names" => "SlideShow",
                    "SlideShow" when key == "Resources" => "SlideResources",
                    "Page" or "Catalog" when key == "OutputIntents" => "OutputIntent",
                    "OutputIntent" when key == "DestOutputProfileRef" => "ProfileReference",
                    "Catalog" when key == "Names" => "Names",
                    "Names" when key == "EmbeddedFiles" => "FileTree",
                    "Catalog" when key == "Outlines" => "Outline",
                    "Outline" when key is "First" or "Last" or "Next" or "Prev" => "Outline",
                    "Page" when key == "Annots" => "Annotation",
                    "Annotation" when key == "Movie" => "Movie",
                    "Annotation" or "Action" when key == "Sound" => "Sound",
                    "Annotation" when key == "RichMediaSettings" => "RichSettings",
                    "RichSettings" when key == "Activation" => "RichActivation",
                    "Page" when key == "PresSteps" => "NavNode",
                    "NavNode" when key is "NA" or "PA" => "Action",
                    "NavNode" when key is "Next" or "Prev" => "NavNode",
                    "Catalog" when key == "AcroForm" => "Form",
                    "Form" when key == "Fields" => "Field",
                    "Field" when key == "Kids" => "Field",
                    "Field" or "Outline" or "Annotation" when key == "A" => "Action",
                    "Page" or "Catalog" or "Annotation" or "Field" when key == "AA" => "Actions",
                    "Annotation" when key == "RichMediaContent" => "RichMedia",
                    "RichMedia" when key == "Assets" => "AssetTree",
                    "RichMedia" when key == "Configurations" => "Configuration",
                    "Configuration" when key == "Instances" => "Instance",
                    "Action" when key == "R" => "Rendition",
                    "Rendition" when key == "R" => "Rendition",
                    "Rendition" when key == "C" => "MediaClip",
                    "MediaClip" when key == "D" && file.Name(owner.Get("S")) == "MCS" => "MediaClip",
                    _ when key == "Ref" && owner.Stream != null && file.Name(owner.Get("Subtype")) == "Form" => "Reference",
                    _ when key == "OPI" && owner.Stream != null => "OPI",
                    "Structure" when key == "Namespaces" => "Namespace",

                    _ when key is "Resources" or "DR" => "Resources",
                    _ when key == "AP" => "Appearances",
                    _ when key is "CharProcs" or "Dests" or "RoleMap" or "ClassMap" or "PieceInfo" or
                        "RoleMapNS" or "Extensions" => "DictionaryKeys",
                    _ => ""
                };
                Add(child, number, path, key, next, page);
            }
        }
    }
}
