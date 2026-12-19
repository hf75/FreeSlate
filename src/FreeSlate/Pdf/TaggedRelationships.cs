using System.Collections.Frozen;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // ISO 32000-2 Annex L, Table L.2, corrected July 2024. The rules
        // below check unconditional exclusions and at-most-one cardinalities.
        // Check the context-sensitive cases separately below.
        sealed record Rule(FrozenSet<string> Names, bool Exclusions, FrozenSet<string> Single);
        static readonly Dictionary<string, Rule> Relationships = RelationshipRules();

        static Dictionary<string, Rule> RelationshipRules()
        {
            var rules = new Dictionary<string, Rule>(StringComparer.Ordinal);
            void Allow(string parents, string children, string single = "") => Add(parents, children, false, single);
            void Except(string parents, string children, string single = "") => Add(parents, children, true, single);
            void Add(string parents, string children, bool exclude, string single)
            {
                var rule = new Rule(children.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToFrozenSet(StringComparer.Ordinal), exclude,
                    single.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToFrozenSet(StringComparer.Ordinal));
                foreach (string parent in parents.Split(' ')) rules.Add(parent, rule);
            }

            Allow("Document DocumentFragment", "Document DocumentFragment Part Div Sect Aside NonStruct P Hn H Title Link Annot Form FENote L Table Figure Formula Artifact", "H");
            Except("Part", "Em Strong Span Ruby RB RT RP Warichu WT WP LI LBody TR TH TD THead TBody TFoot content");
            Except("Div", "content");
            Allow("Sect", "DocumentFragment Part Div Sect Aside NonStruct P Hn H Title Lbl Link Annot Form FENote L Table Caption Figure Formula Artifact", "H");
            Allow("Aside", "Document DocumentFragment Part Div Sect NonStruct P Hn H Lbl Link Annot Form FENote L Table Caption Figure Formula Artifact content", "H Caption");
            Except("NonStruct", "");
            Except("Title", "Document DocumentFragment Sect Hn H Title Sub RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot", "Caption");
            Allow("Sub", "NonStruct Lbl Em Strong Span Link Annot Form Ruby Warichu FENote L Figure Formula Artifact content");
            Allow("P", "NonStruct Sub Lbl Em Strong Span Link Annot Form Ruby Warichu FENote L Table Figure Formula Artifact content");
            Allow("Hn H", "Sect NonStruct Sub Lbl Em Strong Span Link Annot Form Ruby Warichu FENote Figure Formula Artifact content", "Sect");
            Allow("Lbl", "NonStruct Sub Em Strong Span Link Annot Form Ruby Warichu FENote Figure Formula Artifact content");
            Allow("Em Strong Span", "NonStruct Sub Lbl Em Strong Span Link Annot Form Ruby Warichu FENote Figure Formula Artifact content");
            Except("Link", "Document Link RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot");
            Except("Annot", "Document RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot");
            Allow("Form", "Part Div NonStruct Lbl FENote L Table Caption Figure Formula Artifact content", "Caption");
            Allow("Ruby", "NonStruct RB RT RP content");
            Allow("RB RT RP WT", "NonStruct Sub Em Strong Span Link Annot Form Artifact content");
            Allow("Warichu", "NonStruct WT WP content");
            Allow("WP", "NonStruct Sub Em Strong Span Link Annot Form Figure Artifact content");
            Except("FENote", "Document Hn H Title RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot");
            Allow("L", "NonStruct L LI Caption Artifact", "Caption");
            Allow("LI", "Div NonStruct Lbl LBody Artifact content");
            Except("LBody", "Document DocumentFragment Title Lbl RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot", "H Caption");
            Allow("Table", "NonStruct TR THead TBody TFoot Caption Artifact", "THead TFoot Caption");
            Allow("TR", "NonStruct TH TD Artifact");
            Except("TH TD", "Document DocumentFragment Part Aside Title Sub RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot Caption", "H");
            Allow("THead TBody TFoot", "NonStruct TR Artifact");
            Except("Caption", "Document Title RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot Caption", "H");
            Except("Figure", "Document DocumentFragment Title RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot", "H Caption");
            Except("Formula", "Document DocumentFragment Sect Title RB RT RP WT WP LI LBody TR TH TD THead TBody TFoot", "H Caption");
            Except("Artifact", "", "H Caption");
            return rules;
        }

        readonly Dictionary<string,(int? First,int Count)> legacyGroups = new(StringComparer.Ordinal);

        void CheckRelationships()
        {
            bool pdf2 = elements.Values.Any(item => item.Namespace == PdfStructureElement.Pdf2Namespace);
            if (doc.DeclaresMixedInclusion())
            {
                if (!modern) Error("structure.inclusionVersion","An ISO/TS 32005 declaration requires PDF 2.0.","14.8.6");
                mixedRules = modern && elements.Values.Any(e =>
                    e.Namespace != PdfStructureElement.DefaultNamespace ||
                    e.SourceNamespace is not (null or PdfStructureElement.DefaultNamespace));
            }
            if ((doc.IsTagged || pdf2 || mixedRules) && (result.Roots.Count != 1 ||
                (pdf2 || mixedRules) && result.Roots[0].Role != "Document"))
                Error("structure.documentRoot","Expected one top-level element, Document for the PDF 2.0 structure namespace.",
                    pdf2 || mixedRules ? "Annex L" : "14.8.4.2");
            if (pdf2 || doc.IsTagged || mixedRules)
            {
                var path = new Stack<(string? Enclosing,bool Inline,Headings Headings,PdfStructureElement? Parent)>();
                foreach (var (position,leaving) in WalkStructure(result.Roots,ContentItem))
                {
                    if (leaving) { path.Pop(); continue; }
                    var (enclosing,inline,headings,parent) = path.Count == 0 ? (null,false,new Headings(),null) : path.Peek();
                    path.Push(CheckNode(position.Element,enclosing,inline,headings,parent));
                }
            }
            // Old Skia output can have thousands of identical NonStruct
            // violations. Count every direct edge and report a sample owner
            // per standard grouping role so subsequent checks remain visible.
            foreach (var (role,occurrences) in legacyGroups)
            {
                diagnosticObject = occurrences.First;
                Error("structure.groupContent",
                    $"PDF 1.7 grouping role {role} directly owns {occurrences.Count} content item(s) in this tree.","14.8.4.2");
            }
        }

        static bool ContentItem(PdfStructureElement child) => child.MarkedContentId != null || child.ObjectReference != null;

        static bool RequiresGrouping(string type, string key) => type switch
        {
            "Link" or "Annot" => key is "DocumentFragment" or "Part" or "Aside" or "P" or "Hn" or "H"
                or "Title" or "Form" or "L" or "Table" or "Caption" or "BlockQuote" || type == "Annot" && key == "Reference",
            "Form" => key is "Part" or "L" or "Table" or "Figure" or "Formula" or "Code" or "Reference",
            "FENote" or "Note" => key is "DocumentFragment" or "Caption",
            "Caption" or "Code" => key == "DocumentFragment",
            "Figure" => key == "Sub",
            _ => false
        };

        // A logical document or fragment starts its own heading convention.
        sealed class Headings { public bool Plain,Numbered; }

        string? TypeOf(PdfStructureElement item)
        {
            if (item.Namespace == PdfStructureElement.Pdf2Namespace)
                return item.IsNumberedHeading ? "Hn" : item.Role;
            return mixedRules && item.Namespace == PdfStructureElement.DefaultNamespace && LegacyOnly(item.Role)
                ? item.Role : null;
        }

        (string?,bool,Headings,PdfStructureElement) CheckNode(PdfStructureElement parent,string? enclosing,
            bool inline,Headings headings,PdfStructureElement? directParent)
        {
            diagnosticObject = parent.ObjectNumber;
            static bool MathMember(PdfStructureElement? node) =>
                node?.SourceNamespace==MathNamespace || node?.Namespace==MathNamespace;
            bool mathHere=MathMember(parent);
            // EC3 issues 72 and 719. Neither a mapping into MathML nor
            // an alternate mapping out of it removes the requirement for
            // explicit MathML ownership and a math root under Formula.
            if (mathHere && (parent.SourceNamespace!=MathNamespace ||
                !MathMember(directParent) && (parent.SourceRole!="math" ||
                    directParent is not { IsStandard:true, Role:"Formula" })))
                Error("structure.math","MathML requires explicit namespaces and a math root under Formula.","14.8.6.3");
            if (mathHere && parent.Attributes.Any(a => a.Owner != "NSO" || a.Namespace != MathNamespace))
                Error("structure.mathAttribute","MathML attributes require their explicit MathML namespace.","14.8.6.3");
            if (mixedRules && parent.Namespace == PdfStructureElement.DefaultNamespace && !LegacyOnly(parent.Role))
                Error("structure.inclusionNamespace","The declared inclusion profile requires the newer namespace for shared roles.","14.8.6");
            if (parent.IsStandard && parent.Role is "Ruby" or "Warichu") CheckInterlinear(parent);
            string? type = TypeOf(parent);
            if (type is "Document" or "DocumentFragment") headings = new Headings();
            if (type is "Hn" or "H")
            {
                headings.Numbered |= type == "Hn";
                headings.Plain |= type == "H";
                if (headings.Plain && headings.Numbered)
                    Error("structure.headings","A logical document cannot mix H with numbered headings.","14.8.4.3");
            }
            if (parent.IsStandard && parent.Role is "Annot" or "Link" or "Form")
                CheckAnnotationChildren(parent);
            if (type == null && parent.Namespace == PdfStructureElement.DefaultNamespace && doc.IsTagged)
                CheckLegacy(parent);
            // The wrappers are transparent to the restrictions on their
            // contents. Retain the first semantic ancestor through any mix.
            bool wrapper = type is "Part" or "Div" or "NonStruct";
            string? effective = wrapper ? enclosing : type;
            if (type != null)
            {
                if (!Relationships.ContainsKey(type) && !LegacyOnly(type))
                    Error("structure.type", "Unknown standard structure type in the PDF 2.0 namespace.", "14.8.4");
                else CheckChildren(parent,type,effective,inline);
            }
            bool inlineChildren = type is "P" or "H" or "Hn" or "Em" or "Strong" or "Span" or "Lbl" or "Sub"
                or "RB" or "RT" or "RP" or "WT" or "WP" or "Quote" or "Reference" ||
                inline && (wrapper || type is "Link" or "Annot" or "Note" or "Code" or "FENote" or "Form" or "Figure" or "Formula");
            return (effective,inlineChildren,headings,parent);
        }

        void CheckLegacy(PdfStructureElement parent)
        {
            bool group = parent.Role is "Document" or "Part" or "Art" or "Sect" or "Div" or "BlockQuote" or
                "Caption" or "TOC" or "TOCI" or "Index" or "NonStruct" or "Private";
            foreach (var child in parent.Children)
            {
                if (group && ContentItem(child))
                {
                    var (first,count) = legacyGroups.GetValueOrDefault(parent.Role);
                    legacyGroups[parent.Role] = (first ?? diagnosticObject,count+1);
                }
                else if (parent.Role is "Link" or "Annot" && child.IsStandard && child.Role == parent.Role)
                    Error("structure.relationship","Link and Annot cannot contain another instance of their own role.","14.8.4.4");
            }
        }

        void CheckChildren(PdfStructureElement parent,string type,string? effective,bool inline)
        {
            HashSet<string>? unique = null;
            int position = 0, caption = 0;
            foreach (var child in parent.Children)
            {
                string key;
                if (ContentItem(child)) key = "content";
                else
                {
                    position++;
                    if (TypeOf(child) is not string role) continue;
                    key = role;
                    if (key == "Caption") caption = position;
                }
                if (!Allows(type,key) || effective != null && effective != type && !Allows(effective,key) ||
                    inline && effective != null && RequiresGrouping(effective,key))
                    Error("structure.relationship", $"A {type} element may not contain {key} in this context.", "Annex L");
                if ((Once(type,key) || effective != null && Once(effective,key)) && !(unique ??= []).Add(key))
                    Error("structure.multiplicity", $"A {type} element may contain at most one {key}.", "Annex L");
            }
            if (caption > 1 && caption < position)
                Error("structure.captionPosition", "Caption must be the first or the last structure element.", "14.8.4.8.4");
        }

        void CheckInterlinear(PdfStructureElement parent)
        {
            // Annex L [a] and [b] and ISO 32000-1 Table 339.
            var children=parent.InterlinearParts().ToArray();
            if (!mixedRules && children.Any(c=>c.Namespace!=parent.Namespace)) return;
            var sequence=children.Select(c=>c.Role).ToArray();
            string clause = parent.Namespace == PdfStructureElement.Pdf2Namespace ? "14.8.4.7.4" : "14.8.4.4.4";
            if (parent.Role == "Ruby" && sequence is not (["RB", "RT"] or ["RB", "RP", "RT", "RP"]))
                Error("structure.rubySequence", "Ruby requires RB followed by RT or by RP, RT, RP.", clause);
            if (parent.Role == "Warichu" && (sequence.Length!=0 || parent.Namespace==PdfStructureElement.Pdf2Namespace)
                && sequence is not ["WP", "WT", "WP"])
                Error("structure.warichuSequence", "A Warichu assembly places WT between two WP elements.", clause);
        }
    }
}
