using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed record ElementExtent(int Page,int Key,HashSet<int> Marks,bool Measurable);

    // Check the actual content descendants, independently of an enclosing
    // element's own Pg. An OBJR or a form may carry an author-supplied box,
    // but automatic measurement requires only page-level marked sequences.
    ElementExtent? StructureExtent(PdfStructureElement item,HashSet<int>? moving,ref int budget,CancellationToken token)
    {
        if (!IsTagged || !item.IsStandard || item.Role is "Artifact" or "Private") return null;
        int page=0,owner=-1;
        var marks=new HashSet<int>();
        bool measurable=true;
        foreach (var (position,leaving) in WalkStructure([item]))
        {
            if (leaving || position.Element.Source is not { } entry) continue;
            token.ThrowIfCancellationRequested();
            var node=position.Element;
            if ((budget-=1+node.Children.Count)<0) throw new InvalidDataException("Structure extent limit.");
            if (node.ObjectNumber is int n && moving?.Contains(n)==true) return null;
            int count=file.Resolve(entry.Get("K")) switch { null=>0,object?[] array=>array.Length,_=>1 };
            if (node.Children.Count!=count || node.IsStandard && node.Role is "Artifact" or "Private") return null;
            foreach (var child in node.Children)
            {
                if (child.Source is { } member)
                {
                    if (file.Dictionary(member.Get("P"))!=entry) return null;
                    continue;
                }
                if (child.Page is not int p || child.ParentTreeKey is not int key || page!=0 && page!=p ||
                    !ReferenceEquals(Tagged.Bindings.GetValueOrDefault((key,child.MarkedContentId)),node)) return null;
                page=p;
                if (child.MarkedContentId is not int id || child.Stream!=null)
                {
                    measurable=false;
                    continue;
                }
                if (owner>=0 && owner!=key || !marks.Add(id)) return null;
                owner=key;
            }
        }
        return page>0 ? new(page,owner,marks,measurable && marks.Count>0) : null;
    }

    // Keep unrelated attribute objects and their original revision numbers
    // intact, including owners shared through ClassMap. Replace any direct
    // Layout BBox in a private copy and append one current attribute object.
    object WithLayoutBounds(List<object?> attributes,PdfPageRectangle bounds,int revision,string target)
    {
        double[] limits=[bounds.Left,bounds.Bottom,bounds.Right,bounds.Top];
        if (!limits.All(double.IsFinite) || !(bounds.Left<bounds.Right && bounds.Bottom<bounds.Top))
            throw new ArgumentException("Expected finite nonempty layout bounds.");
        var result=new List<object?>();
        for (int i=0;i<attributes.Count;i++)
        {
            object? original=attributes[i];
            if (file.Dictionary(original) is not { } attr || file.Resolve(attr.Get("O")) is not string owner)
                throw new InvalidDataException("Expected an attribute object with an owner.");
            var next=i+1<attributes.Count ? file.Resolve(attributes[i+1]) : null;
            object? oldRevision=null;
            if (next is double or int)
            {
                if (next is double && !file.IntegerValue(next)) throw new InvalidDataException("Invalid attribute revision.");
                oldRevision=attributes[++i];
            }
            bool layout=owner=="Layout" || target=="2.0" && owner=="NSO" &&
                file.Text(file.Dictionary(attr.Get("NS"))?.Get("NS"))=="Layout";
            if (layout && attr.ContainsKey("BBox"))
            {
                if (attr.Stream!=null) throw new NotSupportedException("A stream owns the original BBox.");
                var copy=ObjectPlan.Copy(attr,"BBox");
                if (!copy.Keys.Any(name=>name is not ("O" or "NS"))) continue;
                original=copy;
            }
            result.Add(original);
            if (oldRevision!=null) result.Add(oldRevision);
        }
        var box=new Dict { ["O"]="Layout",["BBox"]=limits.Cast<object>().ToArray() };
        if (result.Count==0 && revision==0) return box;
        result.Add(box);
        if (revision!=0) result.Add(revision);
        return result.ToArray();
    }

    // Withhold partial rectangles when ownership is ambiguous.
    // The source is never edited by this read path.
    internal (int Page,int Count,PageScene Scene)? StructureBoundsScene(int element,CancellationToken token)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckExtraction();
        token.ThrowIfCancellationRequested();
        int budget=1_000_000;
        if (Warnings.Count>0 || file.Resolve(file.Catalog.Get("OCProperties"))!=null ||
            !Tagged.Objects.TryGetValue(element,out var item) ||
            StructureExtent(item,null,ref budget,token) is not { Measurable:true } extent) return null;
        var page=Page(extent.Page);
        if (page.Xfa!=null || file.Resolve(page.Page.Get("StructParent"))!=null) return null;
        for (int i=0;i<pages.Count;i++)
        {
            token.ThrowIfCancellationRequested();
            if (i+1!=extent.Page && file.Resolve(pages[i].Page.Get("StructParents")) is double other &&
                other==extent.Key) return null;
        }
        int matchingEntries=0;
        var root=file.Dictionary(file.Catalog.Get("StructTreeRoot"));
        foreach (var (key,_) in Pairs(root?.Get("ParentTree"),"Nums",rawValues:true))
        {
            token.ThrowIfCancellationRequested();
            if (key is double n && n==extent.Key) matchingEntries++;
        }
        if (matchingEntries!=1) return null;
        var pending=new HashSet<int>(extent.Marks);
        foreach (var (position,leaving) in WalkStructure(Tagged.Roots))
        {
            if (leaving) continue;
            token.ThrowIfCancellationRequested();
            var leaf=position.Element;
            if (leaf.Source is { } source)
            {
                int count=file.Resolve(source.Get("K")) switch { null=>0,object?[] array=>array.Length,_=>1 };
                if (leaf.Children.Count!=count) return null;
            }
            if (leaf.ParentTreeKey!=extent.Key) continue;
            if (leaf.Stream!=null || leaf.Page!=extent.Page || leaf.MarkedContentId is not int id ||
                extent.Marks.Contains(id) && !pending.Remove(id)) return null;
        }
        if (pending.Count>0) return null;
        var ranges=new List<PdfMarkedRange>();
        var collected=new HashSet<int>();
        foreach (var use in ReadProperties(extent.Page,token).Uses)
        {
            token.ThrowIfCancellationRequested();
            if (file.Resolve(use.Properties.Get("MCID")) is not { } mcid) continue;
            var range=use.Location.Range;
            if (!file.IntegerValue(mcid) || range.Program.Kind!="Page") return null;
            int id=(int)(double)mcid;
            if (!extent.Marks.Contains(id)) continue;
            if (!collected.Add(id) || range.Depth!=0 || range.End==null || use.Location.Tag=="Artifact" ||
                range.MarkedContentIds.Count!=1 || ranges.Count>0 &&
                ranges[^1].End!.ProgramOffset>=range.Operands.ProgramOffset) return null;
            ranges.Add(range);
        }
        if (collected.Count!=extent.Marks.Count) return null;
        var selection=new PaintSelection(ranges,token);
        var scene=RenderPage(page,extent.Page,false,selection:selection).Scene;
        return Warnings.Count==0 ? (extent.Page,ranges.Count,scene) : null;
    }
}
