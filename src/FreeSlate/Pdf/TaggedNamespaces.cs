using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // ISO/TS 32005 is an additional declaration. Mixed legacy and PDF 2.0
    // namespaces alone do not turn its requirements into base-PDF errors.
    bool DeclaresMixedInclusion()
    {
        if (DocumentPacket is not { Length: > 0 } bytes) return false;
        try
        {
            XNamespace pdfd = "https://pdfa.org/declarations/";
            var root = LoadPacket(bytes,default).Root!;
            var rdf = RdfMetadata;
            var graph = root.Name == rdf + "RDF" ? root : root.Element(rdf+"RDF");
            if (graph == null) return false;
            foreach (var list in graph.Elements(rdf+"Description").Elements(pdfd+"declarations"))
                foreach (var item in list.Elements(rdf+"Bag").Elements(rdf+"li"))
                {
                    var value = item.Element(rdf+"Description") ?? item;
                    var field = value.Element(pdfd+"conformsTo");
                    string? uri = (string?)field?.Attribute(rdf+"resource") ?? field?.Value ??
                        (string?)value.Attribute(pdfd+"conformsTo");
                    if (uri?.Trim() == "https://pdfa.org/declarations#iso32005") return true;
                }
        }
        catch (Exception ex) when (ex is XmlException or InvalidDataException or NotSupportedException)
        {
            // Reported independently by the metadata validator.
        }
        return false;
    }

    sealed partial class StructureReader
    {
        const string MathNamespace = "http://www.w3.org/1998/Math/MathML";
        bool modern => file.Version == "2.0";
        bool mixedRules;

        internal static bool LegacyType(string role) => role is
            "Document" or "Part" or "Art" or "Sect" or "Div" or "BlockQuote" or "Caption" or
            "TOC" or "TOCI" or "Index" or "NonStruct" or "Private" or "P" or "H" or
            "H1" or "H2" or "H3" or "H4" or "H5" or "H6" or "L" or "LI" or "Lbl" or "LBody" or
            "Table" or "TR" or "TH" or "TD" or "THead" or "TBody" or "TFoot" or
            "Span" or "Quote" or "Note" or "Reference" or "BibEntry" or "Code" or "Link" or "Annot" or
            "Ruby" or "RB" or "RT" or "RP" or "Warichu" or "WT" or "WP" or "Figure" or "Formula" or "Form";

        static bool KnownRole(string role,string space) => space switch
        {
            PdfStructureElement.DefaultNamespace => LegacyType(role),
            PdfStructureElement.Pdf2Namespace => role != "Hn" && Relationships.ContainsKey(role) ||
                role.Length > 1 && role[0] == 'H' && role[1] is >= '1' and <= '9' &&
                    role.AsSpan(1).IndexOfAnyExceptInRange('0','9') < 0,
            MathNamespace => true,
            _ => false
        };

        void CheckMarkInfo()
        {
            if (file.Resolve(file.Catalog.Get("MarkInfo")) is not { } raw) return;
            if (raw is not Dict { Stream:null } info)
            {
                Error("structure.markInfo","Expected a mark information dictionary.","14.7.1");
                return;
            }
            foreach (string key in new[] {"Marked","UserProperties","Suspects"})
                if (file.Resolve(info.Get(key)) is not (null or bool))
                    Error("structure.markInfo",$"MarkInfo {key} must be a boolean.","14.7.1");
        }

        void CheckRoot(Dict root)
        {
            foreach (string key in new[] { "RoleMap","ClassMap","ParentTree","IDTree" })
                if (file.Resolve(root.Get(key)) is not (null or Dict { Stream: null }))
                    Error("structure.root",$"{key} must be a dictionary.");
            if (file.Resolve(root.Get("Namespaces")) is not (null or object?[]))
                Error("structure.namespace","Namespaces must be an array.","14.7.4.2");
            if (!modern && (file.Resolve(root.Get("Namespaces")) != null || file.Resolve(root.Get("PronunciationLexicon")) != null))
                Error("structure.version","Namespace and pronunciation lexicon entries require PDF 2.0.");
            if (file.Resolve(root.Get("PronunciationLexicon")) is { } raw &&
                (raw is not object?[] { Length: > 0 } array || array.Any(v => v is not Reference ||
                   file.Resolve(v) is not Dict { Stream: null })))
                Error("structure.lexicon","PronunciationLexicon needs indirect file specification dictionaries.");
            if (modern && file.Resolve(root.Get("PronunciationLexicon")) is object?[] { Length: > 0 })
                doc.PronunciationHints();
            if (roleMap != null) CheckMappings(roleMap,false);
            int? saved = diagnosticObject;
            foreach (var ns in namespaces)
            {
                diagnosticObject = ns.Number ?? saved;
                if (ns.Stream != null || file.Resolve(ns.Get("Type")) != null && file.Name(ns.Get("Type")) != "Namespace")
                    Error("structure.namespace","Expected a namespace dictionary.","14.7.4.2");
                if (file.Resolve(ns.Get("NS")) is byte[] bytes)
                {
                    string name = file.CheckedText(bytes,owner:diagnosticObject);
                    if (name.Length == 0) Error("structure.namespace","NS must identify a namespace.","14.7.4.2");
                    else if (!Uri.IsWellFormedUriString(name,UriKind.Absolute) && !StandardOwnerName(name))
                        file.Diagnostics?.Advise("StructureNamespaceUri","A URI is recommended for a namespace identifier.",
                            diagnosticObject,"14.7.4.2");
                }
                if (file.Resolve(ns.Get("Schema")) is not (null or byte[] or Dict { Stream: null }))
                    Error("structure.schema","Schema must be a file specification.","14.7.4.2");
                if (file.Resolve(ns.Get("RoleMapNS")) is { } map)
                {
                    if (map is Dict { Stream:null } roles) CheckMappings(roles,true);
                    else Error("structure.roleMap","RoleMapNS must be a dictionary.","14.7.4.2");
                }
            }
            diagnosticObject = saved;
        }

        void CheckMappings(Dict entries,bool scoped)
        {
            foreach (var (key,raw) in entries)
            {
                Charge();
                var target = file.Resolve(raw);
                if (target == null) continue;
                file.MarkupRole(key);
                if (target is string { Length: > 0 }) continue;
                if (scoped && target is object?[] {Length:2} list && file.Resolve(list[0]) is string {Length:>0} &&
                    list[1] is Reference && file.Dictionary(list[1]) is { } ns && namespaces.Contains(ns)) continue;
                Error("structure.roleMap",$"Invalid role mapping for {key}.",scoped ? "14.7.4.2" : "14.7.3");
            }
        }

        void CheckElement(Dict item,string role,string space)
        {
            if (file.Resolve(item.Get("S")) is string original) file.MarkupRole(original);
            if (modern && !doc.IsTagged && !KnownRole(role,space))
                file.Diagnostics?.Advise("StructureRoleMap","Consider a role mapping for this nonstandard structure type.",
                    diagnosticObject,"14.7.3");
            if (doc.IsTagged && !KnownRole(role,space))
                Error("structure.type","Structure type has no mapping to a recognized namespace and type.",
                    modern ? "14.8.6.2" : "14.8.4.1");
            if (!modern && (file.Resolve(item.Get("NS")) != null || file.Resolve(item.Get("Ref")) != null ||
                            file.Resolve(item.Get("Phoneme")) != null || file.Resolve(item.Get("PhoneticAlphabet")) != null))
                Error("structure.version","Namespaces, Ref and pronunciation hints require PDF 2.0.");
            if (file.Resolve(item.Get("ID")) is not (null or byte[]))
                Error("structure.id","Element ID must be a byte string.");
            if (file.Resolve(item.Get("Ref")) is not (null or object?[]))
                Error("structure.ref","Ref must be an array of indirect references.");
            if (file.Resolve(item.Get("R")) is { } revision && !file.IntegerValue(revision))
                Error("structure.revision","Expected a nonnegative attribute revision.");
            if (file.Resolve(item.Get("PhoneticAlphabet")) is not (null or string))
                Error("structure.alphabet","PhoneticAlphabet must be a name.","14.9.6");
            if (file.Resolve(item.Get("Lang")) is { } lang &&
                (lang is not byte[] data || file.CheckedText(data,owner:diagnosticObject) is {Length:>0} value &&
                 !PdfLanguage.Valid(value)))
                Error("structure.language","Lang must specify a language tag or the empty string.","14.9.2");
        }
    }
}
