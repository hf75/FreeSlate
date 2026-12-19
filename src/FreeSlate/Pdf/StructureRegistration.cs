using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        bool ReferencesStream(object? value,Dict stream)
        {
            // Search direct containers of the stream owner. An indirect
            // reference to a different object belongs to a different owner.
            var pending = new Stack<object?>();
            pending.Push(value);
            while (pending.TryPop(out var item))
            {
                Charge();
                if (item is Reference && file.Dictionary(item) == stream) return true;
                IEnumerable<object?>? children = item is Dict d ? d.Values : item as object?[];
                if (children == null) continue;
                foreach (var child in children)
                {
                    if (pending.Count >= budget) throw new InvalidDataException("PDF structure metadata limit.");
                    pending.Push(child);
                }
            }
            return false;
        }

        void RegisterItems()
        {
            var index = new StructureContent(file,doc.IsTagged,parentSlots,owners);
            bool attributes=elements.Values.Any(item=>item.Attributes.Count!=0);
            PdfStructureStyle? style=null;
            var path = new Stack<(PdfStructureElement? Parent,bool Replacement,bool Artifact,bool Illustration,
                string? Watch,int? Subject,StructureContent.BoxCheck? Bounds)>();
            foreach (var (position,leaving) in WalkStructure(result.Roots))
            {
                var node = position.Element;
                if (leaving)
                {
                    if (!ContentItem(node))
                    {
                        path.Pop();
                        style=style?.Parent;
                    }
                    continue;
                }
                var (parent,replacement,artifact,illustration,watch,subject,bounds) = path.Count == 0 ?
                    (null,false,false,false,null,null,null) : path.Peek();
                if (!ContentItem(node))
                {
                    if (attributes)
                    {
                        // Effective placement can depend on the enclosing
                        // block. Validate local usage in this full context.
                        style=new(node,style,modern,null);
                        diagnosticObject=node.ObjectNumber;
                        CheckAttributeContext(node,style);
                    }
                    replacement |= node.ActualText != null || node.AlternateText.Length != 0;
                    artifact |= node.IsStandard && node.Role == "Artifact";
                    if (node.IsStandard)
                    {
                        illustration |= node.Role=="Figure" || !modern && node.Role is "Formula" or "Form";
                        if (doc.IsTagged && node.Role=="Ruby") (watch,subject)=("Ruby",node.ObjectNumber);
                        if (doc.IsTagged && node.Role=="Link")
                        {
                            var links=node.Children.Where(c=>c.ObjectReference?.Subtype=="Link").Take(2).ToArray();
                            if (links.Length!=1 || file.Array(links[0].Target?.Get("QuadPoints")).Length<16)
                                (watch,subject)=("Link",node.ObjectNumber);
                        }
                    }
                    if (node.Source!=null && requiredBounds.Contains(node.Source))
                        bounds=new(node.ObjectNumber,bounds);
                    path.Push((node,replacement,artifact,illustration,watch,subject,bounds));
                    continue;
                }
                if (node.Page is not int p) continue;
                var page = doc.pages[p-1].Page;
                var owner = node.Stream ?? node.Target ?? page;
                if (node.Target is { } target && parent?.IsStandard == true && doc.IsTagged &&
                    (file.Name(target.Get("Type")) == "Annot" ||
                     target.ContainsKey("Rect") && target.ContainsKey("Subtype")))
                {
                    diagnosticObject = parent.ObjectNumber;
                    string kind = file.Name(target.Get("Subtype"));
                    if (parent.Role == "Link" && kind != "Link" || parent.Role == "Form" && kind != "Widget" ||
                        parent.Role == "Annot" && kind is "Link" or "Widget" ||
                        !artifact && kind == "Widget" && parent.Role != "Form" ||
                        !modern && !artifact && kind is not ("Link" or "Widget") && parent.Role != "Annot")
                        Error("structure.annotationType","Annotation subtype is inconsistent with its structural role.",
                            modern ? "14.8.4.7" : "14.8.4.4");
                }
                if (node.MarkedContentId != null || node.Target != null)
                    index.Add(owner,node.MarkedContentId,new(page,parent?.ObjectNumber,replacement,artifact,
                        parent?.IsStandard == true ? parent.Role : null,parent?.SourceRole)
                    {
                        Illustration=illustration,
                        Lines=watch!=null && node.MarkedContentId!=null ? new(watch,subject) : null,
                        Bounds=bounds
                    });
            }
            file.StructureItems = index;
        }
    }
}
