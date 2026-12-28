using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Add passive markup from an annotation-only FDF to a separate
    /// copy of an unsigned document. Existing annotation names are
    /// never replaced. Page ordinals and reply names are local to the FDF.
    /// No actions, file resources or media are activated or attached. A Redact
    /// item adds a pending mark only. It never removes underlying content.</summary>
    public int WriteFdfAnnotationsCopy(Stream output,PdfFdfDocument data,string? password=null,
        X509Certificate2? certificate=null,CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckNewOutput(output);
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant FDF annotation import.");
        if (data.Annotations.Count==0 || data.Fields.Count!=0 || data.Pages.Count!=0 ||
            data.HasDifferences || data.HasScripts || data.EmbeddedCount!=0 || data.HasEmbeddedForm)
            throw new NotSupportedException("Expected an annotation-only FDF without scripts or embedded files.");
        CheckNotePermission("Annots.Create",Version);
        if (ProtectedHistory) throw new NotSupportedException("FDF annotation copy requires an unsigned document.");
        if (data.Identifiers.Count>0 && !file.MatchesFdfId(data.Identifiers[0]))
            throw new InvalidDataException("This FDF names a different PDF identifier.");

        var plan=file.CreatePlan();
        var composer=new FdfComposer(this,plan,cancellationToken);
        composer.AppendMarkup(data);
        CommitFdfCopy(output,plan,composer,[],0,password,certificate,cancellationToken);
        return data.Annotations.Count;
    }

    sealed partial class FdfComposer
    {
        sealed record AddedComment(PdfFdfAnnotation Item,Dict Body,Reference Id);
        readonly List<AddedComment> additions=[];
        internal bool HasMarkup => additions.Count!=0;
        readonly HashSet<int> changedPages=[];
        static readonly HashSet<string> markupKeys=new(StringComparer.Ordinal)
        {
            "Rect","Contents","NM","M","F","AP","AS","Border","C","CA","ca","BM","Lang",
            "T","RC","CreationDate","Subj","IT","RT","Open","Name","State","StateModel","DA","DS",
            "Q","CL","LE","RD","Rotate","BE","BS","IC","L","LL","LLE","LLO","Cap","CP","CO",
            "Measure","Vertices","Path","QuadPoints","InkList","Sy","RO","OverlayText","Repeat"
        };

        internal void AppendMarkup(PdfFdfDocument data)
        {
            AuthorizeSources(data,null);
            var file=target.file;
            var lists=new Dictionary<Dict,object?[]>();
            var used=new HashSet<Dict>();
            var date=InfoStamp(DateTime.UtcNow);
            int total=500000;
            foreach (var group in data.Annotations.GroupBy(a=>a.Page))
            {
                Charge();
                if (group.Key<1 || group.Key>target.pages.Count)
                    throw new InvalidDataException("FDF annotation page is outside the target.");
                var page=target.Page(group.Key).Page;
                var owner=file.ReferenceTo(page);
                changedPages.Add(group.Key);
                var existing=file.Resolve(page.Get("Annots")) switch
                {
                    null when page.Get("Annots")==null => Array.Empty<object?>(),
                    object?[] items=>items,
                    _=>throw new InvalidDataException("Invalid target annotation list.")
                };
                int count=existing.Length+group.Count();
                if ((total-=count)<0 || target.Version!="2.0" && count>8191)
                    throw new InvalidDataException("FDF annotation count limit.");
                var updated=new List<object?>(count);
                var named=new Dictionary<string,(Reference Id,bool Markup)>(StringComparer.Ordinal);
                void Name(string name,Reference id,bool markup)
                {
                    if (name.Length==0) return;
                    if ((remainingNames-=name.Length)<0 || !named.TryAdd(name,(id,markup)))
                        throw new InvalidDataException("Duplicate or excessive FDF annotation name.");
                }

                Reference? trap=null;
                foreach (var raw in existing)
                {
                    Charge();
                    if (trap!=null || file.Dictionary(raw) is not { Stream:null } prior)
                        throw new InvalidDataException("Invalid existing target annotation.");
                    var id=raw is Reference previous ? previous : plan.Add(prior);
                    string type=file.Name(prior.Get("Subtype"));
                    if (type=="TrapNet") trap=id;
                    else updated.Add(id);
                    if (file.Resolve(prior.Get("NM")) is byte[] key)
                    {
                        if (key.Length>remainingNames*2) throw new InvalidDataException("FDF annotation name limit.");
                        Name(file.Text(key),id,PdfFile.IsMarkup(type));
                    }
                }

                // Reserve all output references first. Both a popup and its
                // parent or a reply and its target can be in either order.
                var local=new Dictionary<Dict,AddedComment>();
                foreach (var item in group)
                {
                    Charge();
                    if (!used.Add(item.Data)) throw new InvalidDataException("Repeated FDF annotation.");
                    if (item.Type!="Popup" && (!PdfFile.IsMarkup(item.Type) ||
                        item.Type is "FileAttachment" or "Sound" or "Projection"))
                        throw new NotSupportedException("Expected passive FDF page markup.");
                    if (target.Version!="2.0" && new[]{"ca","BM","Lang","Path"}.Any(k=>input.Resolve(item.Data.Get(k))!=null))
                        throw new NotSupportedException("The selected markup entries require PDF 2.0.");
                    if (item.Type=="Redact" && String.CompareOrdinal(target.Version,"1.7")<0)
                        throw new NotSupportedException("An imported redaction mark requires PDF 1.7.");
                    if (input.Resolve(item.Data.Get("Type")) is not (null or "Annot") ||
                        input.Resolve(item.Data.Get("Rect")) is not object?[] { Length:4 } box ||
                        box.Any(n=>input.Resolve(n) is not double v || !double.IsFinite(v)))
                        throw new InvalidDataException("Invalid FDF annotation type or rectangle.");
                    var body=new Dict { ["Type"]="Annot",["Subtype"]=item.Type,["P"]=owner };
                    var id=plan.Add(body);
                    var added=new AddedComment(item,body,id);
                    local.Add(item.Data,added);
                    additions.Add(added);
                    updated.Add(id);
                    Name(item.Name,id,item.Type!="Popup");
                }
                var parents=new Dictionary<Dict,Reference>();
                foreach (var entry in local.Values)
                {
                    var (item,body,id)=entry;
                    foreach (var (key,raw) in item.Data)
                    {
                        Charge();
                        if (key is "Page" or "P" or "Type" or "Subtype" or "IRT" or "Parent" or "Popup" ||
                            input.Resolve(raw)==null) continue;
                        if (!markupKeys.Contains(key))
                            throw new NotSupportedException("Unsupported or active FDF markup entry.");
                        if (key=="Contents" && item.Contents.Contains('\n'))
                            body[key]=PdfFile.TextBytes(item.Contents.ReplaceLineEndings("\r"));
                        else body[key]=CopyResource(input,raw);
                    }
                    if (item.ReplyTo is string reply)
                    {
                        if (item.Type=="Popup" || !named.TryGetValue(reply,out var found) || !found.Markup || found.Id==id)
                            throw new InvalidDataException("Unknown or invalid page-local FDF reply name.");
                        body["IRT"]=found.Id;
                    }
                    if (input.Resolve(item.Data.Get("Popup")) is { } popup)
                    {
                        if (item.Type=="Popup" || popup is not Dict child || !local.TryGetValue(child,out var linked) ||
                            linked.Item.Type!="Popup" || !parents.TryAdd(child,id))
                            throw new InvalidDataException("Invalid FDF popup relationship.");
                        body["Popup"]=linked.Id;
                        linked.Body["Parent"]=id;
                    }
                }
                foreach (var (raw,entry) in local)
                {
                    var parent=input.Resolve(raw.Get("Parent"));
                    if (entry.Item.Type!="Popup" ? parent!=null :
                        !parents.TryGetValue(raw,out var ownerId) || parent!=null &&
                        (parent is not Dict parentDict || !local.TryGetValue(parentDict,out var markup) || markup.Id!=ownerId))
                        throw new InvalidDataException("Invalid FDF popup parent.");
                }
                if (trap!=null) updated.Add(trap);
                lists[page]=updated.ToArray();
                if (page.Get("LastModified")!=null || page.Get("PieceInfo")!=null)
                    plan.Patch(page)["LastModified"]=date;
            }
            target.TagAnnotations(plan,additions.Where(a=>a.Item.Type!="Popup" && a.Body.Get("State")==null)
                .Select(a=>(a.Item.Page,a.Id,a.Body.Get("IRT") as Reference?)).ToArray(),[]);
            file.SaveNoteLists(plan,lists,[],token);
        }

        internal void AddMarkupAppearances(PdfDocument assembled)
        {
            int number=0;
            Interpreter? graphics=null;
            foreach (var (item,body,id) in additions)
            {
                Charge();
                if (item.Type=="Popup" || body.Get("AP")!=null) continue;
                if (item.Page!=number)
                {
                    number=item.Page;
                    graphics=new Interpreter(assembled.file,assembled.fonts,assembled.hidden,assembled.Page(number),_=>null);
                }
                var resolved=assembled.file.Dictionary(id)!;
                body["AP"]=new Dict { ["N"]=graphics!.SaveMarkupAppearance(plan,resolved,item.Type) };
            }
        }

        internal void VerifyMarkup(PdfDocument doc,PdfDiagnostics report)
        {
            doc.file.CheckImportedMarkup(changedPages.Select(p=>(p,doc.Page(p).Page)),token);
            var check=report.Report();
            if (report.Recovered || report.Omitted!=0)
                throw new InvalidDataException("Incomplete verification of FDF markup.");
            foreach (var problem in check.Issues)
                if (problem.ObjectNumber>=plan.First && problem.Severity is "Error" or "Limitation")
                    throw new InvalidDataException("Invalid imported FDF markup ("+problem.Code+").");
        }
    }
}
