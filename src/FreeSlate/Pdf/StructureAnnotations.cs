using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // Only require a corresponding annotation for a role in use.
        // Empty structural placeholders carry no page content to associate.
        void CheckAnnotationChildren(PdfStructureElement node)
        {
            if (!doc.IsTagged || node.FirstContentPage is null) return;
            Dict? first = null;
            int count = 0;
            HashSet<int>? linkPages=null;
            foreach (var child in node.Children)
            {
                if (child.Target is not { } target ||
                    file.Name(target.Get("Type")) != "Annot" && !target.ContainsKey("Rect")) continue;
                count++;
                if (node.Role=="Link" && child.Page is int page && !(linkPages ??= []).Add(page))
                    file.Diagnostics?.Advise("GroupedLinks",
                        "Multiple annotations for one Link on the same page are deprecated. Consider active quadrilaterals.",
                        node.ObjectNumber,modern ? "14.8.4.7.3" : "14.8.4.4.2");
                first ??= target;
                if (count > 1 && node.Role == "Annot")
                {
                    if (modern && file.Name(first.Get("Subtype")) != file.Name(target.Get("Subtype")))
                        Error("structure.annotationType","An Annot element cannot reference different annotation types.","14.8.4.7.2");
                    if (!modern && !SameAnnotation(first,target))
                        Error("structure.annotationMismatch","Repeated annotations must match apart from their regions.","14.8.4.4.3");
                }
            }

            // EC3 issue 133 permits several Link annotations. Their
            // destinations and actions need not be identical.
            if (node.Role is "Annot" or "Link" && count == 0)
                Error("structure.annotationRequired","No annotation object reference for the associated content.",
                    modern ? node.Role == "Link" ? "14.8.4.7.3" : "14.8.4.7.2" :
                             node.Role == "Link" ? "14.8.4.4.2" : "14.8.4.4.3");
            if (node.Role != "Form" || (modern ? node.PrintField != null : node.PrintField?.Role != null)) return;
            if (count != 1 || !modern && node.Children.Count != 1)
                Error("structure.widgetRequired","An interactive Form must identify a single widget annotation.",
                    modern ? "14.8.4.7.2" : "14.8.4.5");
            else if (!modern && file.Dictionary(file.Dictionary(first!.Get("AP"))?.Get("N")) == null)
                Error("structure.widgetAppearance","The widget of a tagged Form must provide its normal appearance.","14.8.4.5");
        }

        bool SameAnnotation(Dict a,Dict b)
        {
            // StructParent is the unique reverse index, not annotation
            // payload. Compare direct arrays and dictionaries by value.
            bool Same(object? x,object? y,int level)
            {
                Charge();
                if (Equals(x,y)) return true;
                if (level > 48) return false;
                if (x is byte[] xb && y is byte[] yb) return xb.AsSpan().SequenceEqual(yb);
                if (x is object?[] xa && y is object?[] ya)
                {
                    if (xa.Length != ya.Length) return false;
                    for (int i=0;i<xa.Length;i++) if (!Same(xa[i],ya[i],level+1)) return false;
                    return true;
                }
                if (x is Dict xd && y is Dict yd)
                {
                    foreach (var (key,value) in xd)
                    {
                        if (level == 0 && key is "StructParent" or "Rect") continue;
                        if (!Same(value,yd.Get(key),level+1)) return false;
                    }
                    return !yd.Any(p => p.Value != null && !xd.ContainsKey(p.Key) &&
                        (level != 0 || p.Key is not ("StructParent" or "Rect")));
                }
                return false;
            }
            return Same(a,b,0);
        }
    }
}
