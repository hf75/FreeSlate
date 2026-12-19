using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // These are authoring recommendations. Position and surrounding
        // text alone cannot establish the intended meaning of a title,
        // heading, illustration or note.
        readonly HashSet<Dict> requiredBounds=[];

        void CheckSemanticRoles()
        {
            if (!doc.IsTagged) return;
            if (!modern && result.Roots is [var root] && root.IsStandard &&
                root.Role is not ("Document" or "Part" or "Art" or "Sect" or "Div"))
                file.Diagnostics?.Advise("StructureDocument",
                    "Prefer Document for a complete document or a grouping role for a fragment.",
                    root.ObjectNumber,"14.8.4.2");

            HashSet<Dict>? targets=null;
            if (modern && elements.Values.Any(n=>n.Namespace==PdfStructureElement.Pdf2Namespace && n.Role=="FENote"))
            {
                targets=[];
                foreach (var (source,target) in references)
                    if (source!=target.Number) targets.Add(target);
                foreach (var link in elements.Values)
                    if (link.IsStandard && link.Role=="Link")
                        foreach (var child in link.Children)
                            if (child.Target is { } annotation && NoteDestination(annotation) is { } note)
                                targets.Add(note);
            }

            var path=new Stack<(bool Article,bool MultiplePages)>();
            foreach (var (position,leaving) in WalkStructure(result.Roots,ContentItem))
            {
                var node=position.Element;
                if (leaving)
                {
                    bool spans=path.Pop().MultiplePages;
                    if (spans && path.TryPop(out var outer)) path.Push((outer.Article,true));
                    if (!modern && !spans && node.FirstContentPage!=null && node.IsStandard &&
                        node.Role is "Figure" or "Table" && node.Source is { } sourceObject &&
                        !node.Attributes.Any(a=>a.Owner=="Layout" && a.Name=="BBox"))
                        requiredBounds.Add(sourceObject);
                    if (node.IsStandard && node.Role is "TH" or "TD" && node.FirstContentPage!=null &&
                        !node.Attributes.Any(a=>a.Owner=="Layout" && a.Name=="Width"))
                        file.Diagnostics?.Advise("StructureCellWidth","Specify a width when exporting a table cell.",
                            node.ObjectNumber,"14.8.5.4.3");
                    if (node.IsStandard && node.FirstContentPage!=null &&
                        (node.Role is "Figure" or "Formula" || !modern && node.Role=="Form"))
                    {
                        string clause=!modern ? "14.8.4.5" : node.Role=="Figure" ? "14.8.4.8.5" : "14.8.4.8.6";
                        if ((!modern || !spans) && !node.Attributes.Any(a=>a.Owner=="Layout" && a.Name=="BBox"))
                            file.Diagnostics?.Advise("IllustrationBounds",
                                "Supply an illustration BBox for reflow and reuse.",node.ObjectNumber,clause);
                        if (node.ActualText==null && node.AlternateText.Length==0)
                            file.Diagnostics?.Advise("IllustrationDescription",
                                "Give this illustration an alternate description or equivalent replacement text.",node.ObjectNumber,clause);
                    }
                    continue;
                }
                bool article=path.TryPeek(out var enclosing) && enclosing.Article;
                if (node.Namespace==PdfStructureElement.DefaultNamespace && node.Role=="Art")
                {
                    if (article) file.Diagnostics?.Advise("StructureArticle",
                        "Keep article elements disjoint.",node.ObjectNumber,"14.8.4.2");
                    article=true;
                }
                if (node.Namespace==PdfStructureElement.Pdf2Namespace && node.Role=="FENote" &&
                    node.Source is { } source && targets?.Contains(source)!=true)
                    file.Diagnostics?.Advise("StructureNoteReference",
                        "Consider linking to the note with Ref or a local structure destination.",
                        node.ObjectNumber,"14.8.4.5");

                if (!modern && node.IsStandard)
                {
                    CheckLegacyCollections(node);
                    if (node.Role=="Quote" && node.Children.Any(c=>c.IsStandard && c.Role is "P" or "H" or "Table" or "L"))
                        file.Diagnostics?.Advise("LegacyQuote","Prefer BlockQuote for a quotation spanning blocks.",
                            node.ObjectNumber,"14.8.4.4.1");
                }
                bool body=false, title=false, sub=false, other=false, spansPages=false;
                int positionInParent=0;
                foreach (var child in node.Children)
                {
                    if (child.FirstContentPage is int p && node.FirstContentPage!=p)
                        spansPages=true;
                    if (ContentItem(child))
                    {
                        body=true;
                        other=true;
                        continue;
                    }
                    if (child.IsStandard)
                    {
                        if (child.Role=="H" && positionInParent>0)
                            file.Diagnostics?.Advise("StructureHeadingPosition",
                                "Place the unnumbered H first among its parent's structure elements.",
                                child.ObjectNumber,child.Namespace==PdfStructureElement.Pdf2Namespace ? "14.8.4.5" : "14.8.4.3.2");
                        if (child.Namespace==PdfStructureElement.Pdf2Namespace && child.Role=="Title")
                        {
                            if (title || body) file.Diagnostics?.Advise("StructureTitle",
                                "Prefer one title near the start of its enclosing section.",child.ObjectNumber,"14.8.4.5");
                            title=true;
                        }
                        if (child.Namespace==PdfStructureElement.Pdf2Namespace && child.Role=="Sub") sub=true;
                        else if (child.Role!="Artifact") other=true;
                        if (child.Role is "P" or "H" or "L" or "Table" || child.IsNumberedHeading) body=true;
                    }
                    positionInParent++;
                }
                if (sub && other) file.Diagnostics?.Advise("StructureSubCoverage",
                    "Use Sub consistently for the divisions of this block.",node.ObjectNumber,"14.8.4.6");
                path.Push((article,spansPages));
            }
        }

        // PDF 1.7 describes the customary list, index and table shapes.
        // Leave irregular authoring available to readers for inspection.
        void CheckLegacyCollections(PdfStructureElement node)
        {
            if (node.Role is not ("L" or "LI" or "TOC" or "TOCI" or "Table" or "TR" or "THead" or "TBody" or "TFoot"))
                return;
            var roles=node.Children.Where(c=>c.Role!="Private").Select(c=>c.Role).ToArray();
            switch (node.Role)
            {
                case "L":
                    int begin=roles is ["Caption",..] ? 1 : 0;
                    if (roles.Length<=begin || roles.Skip(begin).Any(r=>r!="LI"))
                        file.Diagnostics?.Advise("LegacyList",
                            "Prefer an optional initial caption followed by list items.",node.ObjectNumber,"14.8.4.3.3");
                    break;
                case "LI":
                    if (roles.Any(r=>r is not ("Lbl" or "LBody")))
                        file.Diagnostics?.Advise("LegacyListItem",
                            "Use labels and list bodies within a list item.",node.ObjectNumber,"14.8.4.3.3");
                    break;
                case "TOC" or "TOCI":
                    if (node.Role=="TOC" ? roles.Any(r=>r is not ("TOC" or "TOCI")) :
                        roles.Any(r=>r is not ("Lbl" or "Reference" or "NonStruct" or "P" or "TOC")))
                        file.Diagnostics?.Advise("LegacyContents",
                            "Use TOC sections and TOCI entries with labels, references, descriptions or leaders.",
                            node.ObjectNumber,"14.8.4.2");
                    break;
                default:
                    bool proper=node.Role switch
                    {
                        "TR" => roles.All(r=>r is "TH" or "TD"),
                        "Table" => LegacyRows(roles),
                        _ => roles.All(r=>r=="TR")
                    };
                    if (!proper) file.Diagnostics?.Advise("LegacyTable",
                        "Use rows or body groups between optional head and foot groups. Keep a caption at one end.",
                        node.ObjectNumber,"14.8.4.3.4");
                    break;
            }

            static bool LegacyRows(string[] children)
            {
                int start=0, end=children.Length;
                if (children is ["Caption",..]) start++;
                else if (children is [..,"Caption"]) end--;
                if (start>=end) return false;
                string row=children[start]=="TR" ? "TR" : "TBody";
                if (row=="TBody")
                {
                    if (children[start]=="THead") start++;
                    if (children[end-1]=="TFoot") end--;
                }
                if (start>=end) return false;
                for (int i=start;i<end;i++)
                    if (children[i]!=row) return false;
                return true;
            }
        }

        // The logical tree is being built. Calling the public navigation
        // resolver here would try to construct that same tree recursively.
        Dict? NoteDestination(Dict annotation)
        {
            object? value=file.Resolve(annotation.Get("Dest")) ?? file.Resolve(annotation.Get("A"));
            for (int i=0;i<32 && value!=null;i++)
            {
                Charge();
                switch (file.Resolve(value))
                {
                    case string key:
                        value=doc.destinations.GetValueOrDefault((key,true));
                        break;
                    case byte[] key:
                        Charge(key.Length/64);
                        value=doc.destinations.GetValueOrDefault((Encoding.Latin1.GetString(key),false));
                        break;
                    case Dict {Stream:null} destination when file.Resolve(destination.Get("S")) is null or "GoTo" &&
                        file.Resolve(destination.Get("F"))==null:
                        value=file.Resolve(destination.Get("SD")) ?? destination.Get("D");
                        break;
                    case object?[] {Length:>=2} items when items[0] is Reference:
                        return file.Dictionary(items[0]);
                    default:
                        return null;
                }
            }
            return null;
        }
    }
}
