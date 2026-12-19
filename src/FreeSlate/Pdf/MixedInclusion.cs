namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // ISO/TS 32005:2023, 5 and 7.2. Only the eleven roles found
        // exclusively in PDF 1.7 extend the PDF 2.0 containment model.
        static bool LegacyOnly(string role) => role is "Art" or "TOC" or "TOCI" or "BlockQuote" or
            "Private" or "Note" or "Code" or "Quote" or "Reference" or "Index" or "BibEntry";

        static bool LegacyAllows(string parent,string child)
        {
            if (parent == "Private") return true;
            if (child is "NonStruct" or "Private" or "Artifact") return true;
            return parent switch
            {
                "Art" => child is "DocumentFragment" or "Part" or "Div" or "Sect" or "TOC" or "Aside" or
                    "BlockQuote" or "P" or "Note" or "Code" or "Hn" or "H" or "Title" or "Lbl" or "Link" or
                    "Annot" or "Form" or "FENote" or "Index" or "L" or "Table" or "Caption" or "Figure" or "Formula",
                "TOC" => child is "Part" or "TOC" or "TOCI" or "Caption",
                "TOCI" => child is "Div" or "TOC" or "P" or "Lbl" or "Reference",
                "BlockQuote" => child is "Document" or "DocumentFragment" or "Part" or "Art" or "Div" or "Sect" or
                    "TOC" or "BlockQuote" or "P" or "Note" or "Code" or "Hn" or "H" or "Title" or "Lbl" or
                    "Link" or "Reference" or "Annot" or "Form" or "FENote" or "Index" or "L" or "Table" or
                    "Caption" or "Figure" or "Formula" or "content",
                "Note" => child is "DocumentFragment" or "Part" or "Art" or "Div" or "Sect" or "Aside" or
                    "BlockQuote" or "P" or "Note" or "Code" or "Sub" or "Lbl" or "Em" or "Strong" or "Span" or
                    "Quote" or "Link" or "Reference" or "Annot" or "Form" or "Ruby" or "Warichu" or "FENote" or
                    "Index" or "L" or "BibEntry" or "Table" or "Caption" or "Figure" or "Formula" or "content",
                "Code" => child is "DocumentFragment" or "Part" or "Div" or "Note" or "Em" or "Strong" or
                    "Span" or "Link" or "Reference" or "Annot" or "FENote" or "BibEntry" or "content",
                "Quote" => child is "Note" or "Code" or "Sub" or "Lbl" or "Em" or "Strong" or "Span" or
                    "Quote" or "Link" or "Reference" or "Annot" or "Form" or "Ruby" or "Warichu" or "FENote" or
                    "BibEntry" or "Figure" or "Formula" or "content",
                "Reference" => child is "Note" or "Lbl" or "Em" or "Strong" or "Span" or "Link" or "Annot" or
                    "FENote" or "BibEntry" or "Figure" or "content",
                "Index" => child is "Part" or "Div" or "Sect" or "P" or "Note" or "Hn" or "H" or "Reference" or
                    "Annot" or "FENote" or "L" or "Table" or "Caption" or "Figure" or "Formula",
                "BibEntry" => child is "Part" or "Div" or "P" or "Note" or "Lbl" or "Em" or "Strong" or "Span" or
                    "Link" or "Reference" or "Annot" or "FENote" or "Figure" or "content",
                _ => false
            };
        }

        static bool Allows(string parent,string child)
        {
            if (LegacyOnly(parent)) return LegacyAllows(parent,child);
            if (!Relationships.TryGetValue(parent,out var rule)) return true;
            if (!LegacyOnly(child)) return rule.Names.Contains(child) != rule.Exclusions;
            if (parent is "Div" or "NonStruct" or "Artifact") return true;
            bool document = parent is "Document" or "DocumentFragment" or "Part" or "Sect" or "Aside";
            bool general = parent is "Title" or "Sub" or "P" or "Hn" or "H" or "Lbl" or "Em" or "Strong" or
                "Span" or "Link" or "Annot" or "Form" or "FENote" or "LBody" or "TH" or "TD" or
                "Caption" or "Figure" or "Formula";
            return child switch
            {
                "Art" => document || parent is "Hn" or "H" or "Link" or "Annot" or "FENote" or "LBody" or
                    "TH" or "TD" or "Caption" or "Figure",
                "BibEntry" => general && parent != "FENote" || parent == "Part",
                "BlockQuote" => document || parent is "Link" or "Annot" or "FENote" or "LBody" or "Caption" or "Figure" or "Formula",
                "Code" or "Note" => document || general,
                "Index" => document || parent is "LBody" or "TH" or "TD" or "Caption" or "Figure" or "Formula",
                "Private" => parent != "Annot",
                "Quote" => general && parent != "Form" || parent is "RB" or "RT" or "RP" or "WT" or "WP",
                "Reference" => general || parent is "Part" or "Aside" or "RB" or "RT" or "RP" or "WT" or "WP",
                "TOC" => document,
                "TOCI" => parent == "Part",
                _ => false
            };
        }

        static bool Once(string parent,string child) => child == "Caption" ||
            Relationships.GetValueOrDefault(parent)?.Single.Contains(child) == true ||
            parent is "Art" or "BlockQuote" && child == "H" ||
            parent is "H" or "Hn" && child == "Art";
    }
}
