using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One existing page-level marked sequence in a legacy NonStruct
/// element. The author supplies the role, Span for text or Figure for a
/// graphic. Figures require a bounding box in default page user space.</summary>
public sealed record PdfStructureMarkWrapper(int Page,int MarkedContentId,string Role)
{
    public PdfPageRectangle? Bounds { get; init; }
    public string? AlternateText { get; init; }
}

public sealed partial class PdfDocument
{
    readonly record struct MarkAssignment(Reference? Parent,Reference? Prior=null,PdfStructureArtifact? Artifact=null);

    // 14.8.4.2 of ISO 32000-1. Preserve each selected real item at its
    // old K position under the author's chosen child, including the MCID
    // and any extra entries in a marked-content reference. Explicitly
    // designated artifacts leave the logical content hierarchy.
    void RepairLegacyMarks(ObjectPlan plan,Dict root,string target,PdfStructureElement item,Dict group,
        List<object?> kids,IReadOnlyList<PdfStructureMarkWrapper> wrappers,IReadOnlyList<PdfStructureArtifact> artifacts,
        Dictionary<int,Dictionary<int,MarkAssignment>> assignments,Func<string,byte[]> text,CancellationToken token)
    {
        if (!IsTagged || Version is not ("1.4" or "1.5" or "1.6" or "1.7") ||
            target is not ("1.4" or "1.5" or "1.6" or "1.7") ||
            item is not { Role:"NonStruct",SourceRole:"NonStruct",Namespace:PdfStructureElement.DefaultNamespace } ||
            file.Resolve(group.Get("NS"))!=null)
            throw new NotSupportedException("Content repair requires a tagged PDF 1.4–1.7 NonStruct element.");
        var roleMap=file.Resolve(root.Get("RoleMap"));
        if (roleMap is not (null or Dict { Stream:null }) || file.Resolve((roleMap as Dict)?.Get("NonStruct"))!=null ||
            kids.Count!=item.Children.Count)
            throw new InvalidDataException("Expected unambiguous legacy structure roles and children.");
        var pending=new Dictionary<(int Page,int Id),PdfStructureMarkWrapper>();
        foreach (var change in wrappers)
        {
            token.ThrowIfCancellationRequested();
            if (change==null || change.Role is not ("Span" or "Figure") ||
                file.Resolve((roleMap as Dict)?.Get(change.Role))!=null ||
                (change.Role=="Figure")!=change.Bounds.HasValue ||
                !pending.TryAdd((change.Page,change.MarkedContentId),change))
                throw new ArgumentException("Expected distinct marked sequences with unmodified Span or Figure roles and bounds for each Figure.");
        }

        var decorative=new Dictionary<(int Page,int Id),PdfStructureArtifact>();
        foreach (var mark in artifacts)
        {
            token.ThrowIfCancellationRequested();
            if (mark==null || mark.Type is not ("Background" or "Layout" or "Page" or "Pagination") ||
                mark.Type=="Background" && (target!="1.7" || mark.Bounds==null) ||
                pending.ContainsKey((mark.Page,mark.MarkedContentId)) ||
                !decorative.TryAdd((mark.Page,mark.MarkedContentId),mark))
                throw new ArgumentException("Expected distinct artifact marks. Background requires PDF 1.7 and bounds.");
        }
        var owner=file.ReferenceTo(group);
        for (int i=0;i<kids.Count;i++)
        {
            token.ThrowIfCancellationRequested();
            if (item.Children[i] is not { MarkedContentId:int id,Page:int page,Stream:null }) continue;
            bool wrap=pending.Remove((page,id),out var change);
            if (!wrap && !decorative.ContainsKey((page,id))) continue;
            var raw=file.Resolve(kids[i]);
            var mcr=raw as Dict;
            if (mcr!=null && (file.Name(mcr.Get("Type"))!="MCR" ||
                file.Resolve(mcr.Get("Stm"))!=null || file.Resolve(mcr.Get("StmOwn"))!=null))
                throw new InvalidDataException("Only direct page marks can be wrapped.");
            var pg=file.Resolve(mcr?.Get("Pg"))==null ? group.Get("Pg") : mcr!.Get("Pg");
            var pageRef=file.ReferenceTo(pages[page-1].Page);
            if (pg is not Reference r || r!=pageRef)
                throw new InvalidDataException("A direct mark must have a matching page reference.");
            if (!assignments.TryGetValue(page,out var byId)) assignments.Add(page,byId=[]);
            if (change==null)
            {
                if (kids[i] is not double || !decorative.Remove((page,id),out var artifact) ||
                    !byId.TryAdd(id,new(null,owner,artifact)))
                    throw new ArgumentException("Expected a unique direct integer child for each artifact.");
                kids[i]=null;
                continue;
            }
            var child=new Dict { ["Type"]="StructElem",["S"]=change.Role,["P"]=owner,["Pg"]=pageRef,["K"]=kids[i] };
            if (change.AlternateText!=null) child["Alt"]=text(change.AlternateText);
            if (change.Bounds is { } box)
            {
                double[] limits=[box.Left,box.Bottom,box.Right,box.Top];
                if (!limits.All(double.IsFinite) || !(box.Left<box.Right && box.Bottom<box.Top))
                    throw new ArgumentException("Expected finite, nonempty figure bounds.");
                child["A"]=new Dict { ["O"]="Layout",["BBox"]=limits.Cast<object>().ToArray() };
            }
            var reference=plan.Add(child);
            kids[i]=reference;
            if (!byId.TryAdd(id,new(reference,owner)))
                throw new ArgumentException("A page MCID can be assigned only once.");
        }
        if (pending.Count!=0 || decorative.Count!=0)
            throw new ArgumentException("Expected direct page marks of this grouping element.");
        if (artifacts.Count>0) kids.RemoveAll(k=>k==null);
    }

    // Ordinary additions need an unclaimed slot. Replacements also need
    // one incoming link to the group, one existing content reference, and
    // a unique page-level parent key. Recheck raw K edges because the
    // reader omits repeated or cyclic children from the public traversal.
    void CheckPriorAssignments(Dict root,Dictionary<int,Dictionary<int,MarkAssignment>> assignments,
        CancellationToken token)
    {
        var groups=new HashSet<Reference>();
        var pagesByKey=new Dictionary<int,int>();
        var selected=new HashSet<(int Page,int Id)>();
        var replaced=new Dictionary<int,int>();
        foreach (var (page,edits) in assignments)
        {
            token.ThrowIfCancellationRequested();
            foreach (var (id,binding) in edits)
                if (binding.Prior is { } group)
                {
                    if (binding.Artifact!=null)
                    {
                        if (pages[page-1].Page.Get("Contents") is not Reference content ||
                            !replaced.TryAdd(content.Id,page) && replaced[content.Id]!=page)
                            throw new InvalidDataException("Expected an unshared page program.");
                    }
                    groups.Add(group);
                    selected.Add((page,id));
                    var raw=file.Resolve(pages[page-1].Page.Get("StructParents"));
                    if (raw is not double key || !file.IntegerValue(raw) ||
                        !pagesByKey.TryAdd((int)key,page) && pagesByKey[(int)key]!=page)
                        throw new InvalidDataException("Invalid or shared structure parent key.");
                }
        }
        var pending=new HashSet<Reference>(groups);
        int budget=2_000_000;
        void CheckEdges(Dict parent)
        {
            void Check(object? raw)
            {
                if (--budget<0) throw new InvalidDataException("Structure parent check limit.");
                if (raw is Reference r && groups.Contains(r) &&
                    (!pending.Remove(r) || file.Dictionary(file.Dictionary(r)?.Get("P"))!=parent))
                    throw new InvalidDataException("A wrapped group must have a single consistent parent.");
            }
            var raw=parent.Get("K");
            if (file.Resolve(raw) is object?[] items)
                foreach (var item in items) Check(item);
            else Check(raw);
        }

        if (groups.Count>0)
        {
            CheckEdges(root);
            for (int i=0;i<pages.Count;i++)
            {
                token.ThrowIfCancellationRequested();
                if (replaced.Count>0)
                {
                    var contents=pages[i].Page.Get("Contents");
                    void CheckStream(object? raw)
                    {
                        if (--budget<0) throw new InvalidDataException("Page stream check limit.");
                        if (raw is Reference r && replaced.TryGetValue(r.Id,out int selectedPage) && selectedPage!=i+1)
                            throw new InvalidDataException("Another page uses this content stream.");
                    }
                    if (file.Resolve(contents) is object?[] items)
                        foreach (var member in items) CheckStream(member);
                    else CheckStream(contents);
                }
                if (file.Resolve(pages[i].Page.Get("StructParents")) is double n &&
                    pagesByKey.TryGetValue((int)n,out int owner) && owner!=i+1)
                    throw new InvalidDataException("Another page uses the structure parent key.");
            }
        }
        foreach (var (position,leaving) in WalkStructure(Tagged.Roots))
        {
            if (leaving) continue;
            token.ThrowIfCancellationRequested();
            var element=position.Element;
            if (groups.Count>0 && element.Source is { } d) CheckEdges(d);
            if (element.StreamObjectNumber is int stream && replaced.ContainsKey(stream))
                throw new InvalidDataException("The selected program is explicitly referenced by a marked-content item.");
            if (element.ParentTreeKey is int k && pagesByKey.TryGetValue(k,out int subject) &&
                (element.Stream!=null || element.MarkedContentId==null || element.Page!=subject))
                throw new InvalidDataException("Another object uses the structure parent key.");
            if (element is { Stream:null,Page:int page,MarkedContentId:int id } &&
                assignments.TryGetValue(page,out var additions) && additions.ContainsKey(id) &&
                !selected.Remove((page,id)))
                throw new InvalidDataException("This marked sequence already belongs to a structure element.");
        }
        if (selected.Count!=0 || pending.Count!=0)
            throw new InvalidDataException("Unresolved structure content or parent.");
    }
}
