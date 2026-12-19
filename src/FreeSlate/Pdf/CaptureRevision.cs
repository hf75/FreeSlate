using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    void BuildCaptureChanges(ObjectPlan plan,IReadOnlyList<PdfCaptureEdit> edits,string target,CancellationToken token)
    {
        RequireDocumentChange();
        if (string.CompareOrdinal(target,"1.3")<0)
            throw new NotSupportedException("Web Capture requires PDF 1.3.");
        new CaptureWriter(this,plan,target=="2.0" ? target : "1.7",token).Apply(edits);
    }

    // The existing pages and images keep their identity. A member can move
    // between sets in either edit order. Rebuild only the two capture trees.
    sealed partial class CaptureWriter(PdfDocument doc,ObjectPlan plan,string edition,CancellationToken token)
    {
        readonly PdfFile file=doc.file;
        readonly Dictionary<Reference,Dict> sets=[];
        readonly Dictionary<Dict,Reference> direct=[];
        readonly Dictionary<Dict,Reference> owners=[];
        readonly HashSet<Reference> editing=[];
        readonly HashSet<Dict> assigned=[];
        readonly Dictionary<string,List<Reference>> ids=new(StringComparer.Ordinal), urls=new(StringComparer.Ordinal);
        readonly Dictionary<Dict,List<int>> imagePages=[];
        int budget=2_000_000;
        long bytes=32_000_000;

        void Charge(int length=0)
        {
            token.ThrowIfCancellationRequested();
            if (--budget<0 || (bytes-=length)<0)
                throw new InvalidDataException("PDF Web Capture revision limit.");
        }

        public void Apply(IReadOnlyList<PdfCaptureEdit> edits)
        {
            var catalog=plan.Patch(file.Catalog);
            if (file.Resolve(file.Catalog.Get("Names")) is { } rawNames && rawNames is not Dict { Stream:null })
                throw new InvalidDataException("Invalid Web Capture name directory.");
            var names=ObjectPlan.Copy(catalog.Get("Names") as Dict ?? file.Dictionary(file.Catalog.Get("Names")));
            var info=file.Resolve(file.Catalog.Get("SpiderInfo"));
            if (info is Dict { Stream:null } prior) ReadHistory(prior);
            else if (info!=null) throw new InvalidDataException("Invalid Web Capture information dictionary.");
            if (file.Resolve(file.Dictionary(file.Catalog.Get("URI"))?.Get("Base")) is byte[] data && data.All(b=>b<128))
                baseUrl=Encoding.ASCII.GetString(data);

            ReadDirectory("IDS",ids,true);
            ReadDirectory("URLS",urls,false);
            var byNumber=sets.Keys.Where(r=>r.Id<plan.First).ToDictionary(r=>r.Id);
            foreach (var edit in edits)
            {
                Charge();
                ArgumentNullException.ThrowIfNull(edit);
                if (edit.ExistingSet is int number)
                {
                    if (!byNumber.TryGetValue(number,out var r) || !editing.Add(r))
                        throw new ArgumentException("Expected a distinct existing Web Capture set.");
                }
                if (edit.Remove)
                {
                    if (edit.ExistingSet==null || edit!=new PdfCaptureEdit { ExistingSet=edit.ExistingSet,Remove=true })
                        throw new ArgumentException("Removing a capture set requires just its existing object number.");
                    continue;
                }
                if (edit.Data==null || edit.Sources is not { Count:>0 } ||
                    (edit.Pages==null)==(edit.Images==null) || edit.Pages?.Count==0 || edit.Images?.Count==0)
                    throw new ArgumentException("Expected source data, origins and either pages or image objects.");
                if (edit.Images==null) continue;
                if (edit.Text!=null || edit.Title!=null || edit.AuxiliaryIdentifiers!=null ||
                    edit.PdfSource || edit.PreferredZoom!=null)
                    throw new ArgumentException("Page-only options cannot be used with an image set.");
                foreach (int image in edit.Images)
                {
                    Charge();
                    imagePages.TryAdd(file.CaptureImage(image),[]);
                }
            }

            // Release every changed old membership before any new claim.
            foreach (var (member,r) in owners)
                if (editing.Contains(r) && file.Resolve(member.Get("ID"))!=null) ChangeMember(member)["ID"]=null;
            foreach (var group in ids.Values.Concat(urls.Values)) group.RemoveAll(editing.Contains);
            if (imagePages.Count!=0) doc.CountCaptureImages(imagePages,()=>Charge());
            foreach (var edit in edits)
            {
                if (edit.Remove) continue;
                if (edit.ExistingSet is int n)
                {
                    var r=byNumber[n];
                    var patch=plan.Patch(sets[r]);
                    foreach (string key in new[]{"T","TID","TS","CT","R"}) patch[key]=null;
                    WriteSet(edit,r,patch);
                }
                else
                {
                    var record=new Dict();
                    WriteSet(edit,plan.Add(record),record);
                }
            }

            WriteDirectory(names,"IDS",ids,true);
            WriteDirectory(names,"URLS",urls,false);
            catalog["Names"]=names;
            var history=ObjectPlan.Copy(info as Dict,"C","V");
            object version=1d;
            file.RememberReal(version,"1.0"u8,true);
            history["V"]=version;
            if (commands.Count!=0) history["C"]=commands.ToArray();
            catalog["SpiderInfo"]=history;
        }

        void ReadDirectory(string key,Dictionary<string,List<Reference>> index,bool byId)
        {
            foreach (var (value,raw) in file.NamedEntries(key))
            {
                Charge(value.Length);
                if (byId ? value.Length!=16 : value.Length==0 || value.Any(c=>c>=128))
                    throw new InvalidDataException("Invalid Web Capture directory key.");
                string name=byId ? Convert.ToHexString(value) : Encoding.ASCII.GetString(value);
                if (!byId && PdfCaptureUrl.Parse(name,baseUrl,edition).Key!=name)
                    throw new InvalidDataException("Expected canonical URLS directory keys.");
                List<Reference> group=[];
                index.Add(name,group);
                var children=file.Resolve(raw) is object?[] items ? items : [raw];
                if (children.Length==0) throw new InvalidDataException("Empty Web Capture directory entry.");
                var distinct=new HashSet<Reference>();
                foreach (var child in children)
                {
                    Charge();
                    if (file.Dictionary(child) is not { Stream:null } d ||
                        file.Resolve(d.Get("ID")) is not byte[] { Length:16 } id || byId && !value.AsSpan().SequenceEqual(id))
                        throw new InvalidDataException("Invalid content set in Web Capture directory.");
                    if (!direct.TryGetValue(d,out var r))
                    {
                        r=child is Reference original ? original : plan.Add(d);
                        direct.Add(d,r);
                        sets.Add(r,d);
                        if (file.Array(d.Get("O")) is not { Length:>0 } members ||
                            file.Name(d.Get("S")) is not ("SPS" or "SIS"))
                            throw new InvalidDataException("Invalid Web Capture set membership.");
                        bool pages=file.Name(d.Get("S"))=="SPS";
                        foreach (var member in members)
                        {
                            Charge();
                            if (member is not Reference m || file.Dictionary(m) is not { } target ||
                                (pages ? target.Stream!=null || file.Name(target.Get("Type"))!="Page" :
                                    target.Stream==null || file.Name(target.Get("Subtype"))!="Image") ||
                                !owners.TryAdd(target,r) || file.Resolve(target.Get("ID")) is { } current &&
                                    (current is not byte[] bytes || !bytes.AsSpan().SequenceEqual(id)))
                                throw new InvalidDataException("Invalid or ambiguous Web Capture member.");
                        }
                    }
                    if (distinct.Add(r)) group.Add(r);
                }
            }
        }

        void WriteDirectory(Dict names,string key,Dictionary<string,List<Reference>> index,bool byId)
        {
            if (index.Count==0 && names.Get(key)==null) return;
            var original=file.Dictionary(names.Get(key));
            var entries=index.Where(pair=>pair.Value.Count>0).Select(pair=>
                (byId ? Convert.FromHexString(pair.Key) : Encoding.ASCII.GetBytes(pair.Key),
                pair.Value.Count==1 ? (object)pair.Value[0] : pair.Value.Cast<object>().ToArray()));
            names[key]=PdfFile.MakeNameTree(plan,entries,original);
        }

        Dict ChangeMember(Dict member)
        {
            var patch=plan.Patch(member);
            patch.Stream??=member.Stream;
            return patch;
        }

        void WriteSet(PdfCaptureEdit edit,Reference r,Dict record)
        {
            bool pages=edit.Pages!=null;
            bool pdf=edit.PdfSource || edit.ContentType!=null && MediaContentType.TryParse(edit.ContentType,out var typeName) &&
                typeName.Split(';',2)[0].Equals("application/pdf",StringComparison.OrdinalIgnoreCase);
            byte[] id=pages ? PdfCaptureIdentity.PageIdentifier(edit.Data,edit.AuxiliaryIdentifiers??[],pdf)
                : PdfCaptureIdentity.Identifier(edit.Data);
            record["Type"]="SpiderContentSet";
            record["S"]=pages ? "SPS" : "SIS";
            record["ID"]=id;
            if (edit.ContentType is { } type) record["CT"]=ContentType(type);
            if (edit.Created is { } created) record["TS"]=Stamp(created);
            if (edit.Title is { } title)
            {
                var bytes=PdfFile.TextBytes(title);
                Charge(bytes.Length);
                record["T"]=bytes;
            }
            if (edit.Text is { } text) record["TID"]=PdfCaptureIdentity.Identifier(text);

            var members=new List<object>();
            var counts=new List<object>();
            int zooms=0;
            foreach (int number in edit.Pages ?? edit.Images!)
            {
                Charge();
                var member=pages ? doc.Page(number).Page : file.CaptureImage(number);
                if (!assigned.Add(member) || (owners.TryGetValue(member,out var owner) ?
                    !editing.Contains(owner) : file.Resolve(member.Get("ID"))!=null))
                    throw new ArgumentException("The capture member already belongs to a set or carries another identifier.");
                var patch=ChangeMember(member);
                if (member.Values.Any(v=>v is Reference parent && parent==r))
                    throw new ArgumentException("A capture member cannot refer directly to the owning set.");
                patch["ID"]=id;
                members.Add(file.ReferenceTo(member));
                if (!pages) counts.Add(imagePages[member].Count);
                else if (edit.PreferredZoom!=null && edit.PreferredZoom.TryGetValue(number,out var zoom))
                {
                    if (zoom<=0 || !double.IsFinite(zoom)) throw new ArgumentException("Expected a positive capture zoom.");
                    patch["PZ"]=zoom;
                    zooms++;
                }
            }
            if (zooms!=(edit.PreferredZoom?.Count??0))
                throw new ArgumentException("A capture zoom must refer to a page in the set.");
            record["O"]=members.ToArray();
            if (!pages) record["R"]=counts.Count==1 ? counts[0] : counts.ToArray();
            var aliases=new HashSet<string>(StringComparer.Ordinal);
            record["SI"]=Sources(edit.Sources!,pages,id,aliases);
            Add(ids,Convert.ToHexString(id));
            foreach (string key in aliases) Add(urls,key);

            void Add(Dictionary<string,List<Reference>> index,string key)
            {
                if (!index.TryGetValue(key,out var group)) index.Add(key,group=[]);
                group.Add(r);
            }
        }
    }
}
