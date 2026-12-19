using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class CaptureReader(PdfDocument doc)
    {
        readonly PdfFile file=doc.file;
        readonly PdfDiagnostics? report=doc.file.Diagnostics;
        readonly Dictionary<Dict,int> indexes=[], owners=[], pageNumbers=[];
        readonly Dictionary<string,List<int>> ids=new(StringComparer.Ordinal), urls=new(StringComparer.Ordinal);
        readonly List<Dict> sets=[];
        readonly Dictionary<int,double> zoom=[];
        readonly Dictionary<Dict,PdfCaptureCommand> commands=[];
        readonly Dictionary<Dict,List<int>> imagePages=[];
        readonly HashSet<(string Id,int Set)> registrations=[];
        int budget=2_000_000;
        long bytes=32_000_000;
        string? baseUrl;

        void Charge(int units=1,int length=0)
        {
            report?.Cancellation.ThrowIfCancellationRequested();
            if ((budget-=units)<0 || (bytes-=length)<0)
                throw new InvalidDataException("PDF Web Capture inspection limit.");
        }
        void Error(string clause,string key,string text,int? owner)
        {
            if (report==null) return;
            int? saved=report.ObjectNumber;
            report.ObjectNumber=owner;
            report.Add("14.10."+clause,"capture."+key,text);
            report.ObjectNumber=saved;
        }
        object? Get(Dict d,string key) => file.Resolve(d.Get(key));

        string? Ascii(object? value)
        {
            if (value is not byte[] data) return null;
            Charge(length:data.Length);
            return data.Any(b=>b>=128) ? null : Encoding.ASCII.GetString(data);
        }

        string? Date(Dict d,string key,string clause)
        {
            if (Get(d,key) is not { } entry) return null;
            if (entry is byte[] data && file.ValidDate(entry)) return file.Text(data);
            Error(clause,"date","Expected a PDF date in /"+key+".",d.Number);
            return null;
        }

        string? ContentType(Dict d,string clause)
        {
            if (Get(d,"CT") is not { } entry) return null;
            string? type=Ascii(entry);
            if (type==null || !MediaContentType.TryParse(type,out _))
                Error(clause,"contentType","Expected an ASCII MIME content type.",d.Number);
            return type;
        }

        string? Canonical(string? raw)
        {
            if (raw is not {Length:>0}) return null;
            if (baseUrl!=null)
            {
                int first=raw.AsSpan().IndexOfAny(":/?#");
                if (first<0 || raw[first]!=':') Charge(length:baseUrl.Length);
            }
            try { return PdfCaptureUrl.Parse(raw,baseUrl,file.Version=="2.0" ? "2.0" : "1.7").Key; }
            catch (FormatException) { return null; }
        }

        string? Identifier(object? raw,string clause,int? owner,string key)
        {
            if (raw is byte[] {Length:16} data) return Convert.ToHexString(data);
            Error(clause,"identifier",$"Expected a 16-byte capture identifier for {key}.",owner);
            return null;
        }

        public PdfWebCapture Read()
        {
            var names=file.Dictionary(file.Catalog.Get("Names"));
            var catalog=file.Catalog;
            baseUrl=Ascii(file.Resolve(file.Dictionary(catalog.Get("URI"))?.Get("Base")));
            var history=new List<PdfCaptureCommand>();
            double? version=null;
            if (file.Dictionary(catalog.Get("SpiderInfo")) is { Stream:null } info)
            {
                version=Get(info,"V") as double?;
                if (version!=1) Error("2","version","Expected Web Capture version 1.0.",info.Number ?? catalog.Number);
                if (Get(info,"C") is { } entries)
                {
                    if (entries is not object?[] values)
                        Error("2","history","Expected an array of indirect command references.",info.Number);
                    else foreach (var raw in values)
                    {
                        Charge();
                        if (Command(raw,info.Number,"2") is { } command) history.Add(command);
                    }
                }
            }

            var keyTree=names?.Get("IDS");
            var urlTree=names?.Get("URLS");
            if (urlTree!=null || keyTree!=null)
            {
                Directory(keyTree,true);
                Directory(urlTree,false);
                foreach (var d in sets)
                {
                    if (Get(d,"S") is not "SIS" || Get(d,"O") is not object?[] refs) continue;
                    Charge(refs.Length);
                    foreach (var item in refs)
                        if (file.Dictionary(item) is { Stream:not null } image && Get(image,"Subtype") is "Image")
                            imagePages.TryAdd(image,[]);
                }
            }
            if (imagePages.Count!=0) doc.CountCaptureImages(imagePages,()=>Charge());
            for (int i=0;i<doc.pages.Count;i++)
            {
                var page=doc.pages[i].Page;
                if (sets.Count>0) pageNumbers[page]=i+1;
                if (Get(page,"PZ") is { } factor)
                {
                    if (factor is double n && n>0) zoom.Add(i+1,n);
                    else Error("6","zoom","Preferred zoom must be a positive number.",page.Number);
                }
            }

            var resolved=new List<PdfCaptureSet>();
            for (int i=0;i<sets.Count;i++) resolved.Add(ContentSet(sets[i],i));
            if (report!=null)
            {
                foreach (var page in doc.pages) CheckParent(page.Page);
                foreach (var image in file.CaptureImages()) CheckParent(image);
                foreach (var member in owners.Keys) CheckDirectParent(member);
                CheckSettings();
            }
            var directory=new PdfWebCapture(file.Version=="2.0" ? "2.0" : "1.7",version,history,resolved,urls,ids,zoom,
                doc.pages.Count,imagePages.Where(pair=>pair.Key.Number!=null)
                    .ToDictionary(pair=>pair.Key.Number!.Value,pair=>pair.Value),baseUrl);
            foreach (var (source,command) in commands) directory.Payloads.Add(command,source);
            return directory;
        }

        void Directory(object? root,bool byId)
        {
            if (root==null) return;
            foreach (var (rawKey,rawValue) in doc.Pairs(root,"Names"))
            {
                Charge();
                string? key;
                if (byId) key=Identifier(rawKey,"3.3",null,"IDS");
                else
                {
                    var url=Ascii(rawKey);
                    key=Canonical(url);
                    if (key==null || key!=url && (key.StartsWith("http:",StringComparison.Ordinal) ||
                        key.StartsWith("ftp:",StringComparison.Ordinal) || key.StartsWith("file:",StringComparison.Ordinal)))
                        Error("3.2","urlKey","A URLS name tree key must be canonical.",null);
                }
                List<int> values=[];
                if (key!=null)
                {
                    var directory=byId ? ids : urls;
                    if (directory.TryGetValue(key,out var existing))
                    {
                        Charge(existing.Count);
                        values=existing;
                    }
                    else directory.Add(key,values);
                }
                var children=rawValue is object?[] array ? array : [rawValue];
                if (children.Length==0) Error("3.1","directory","Empty content set array.",null);
                var unique=new HashSet<int>(values);
                foreach (var item in children)
                {
                    Charge();
                    if (file.Resolve(item) is not Dict { Stream:null } set)
                    {
                        Error("3.1","directory","Expected a content set or array of content sets.",null);
                        continue;
                    }
                    if (!indexes.TryGetValue(set,out int index))
                    {
                        indexes[set]=index=sets.Count;
                        sets.Add(set);
                    }
                    if (unique.Add(index)) values.Add(index);
                    if (byId && key!=null) registrations.Add((key,index));
                    if (byId && key!=null && (Get(set,"ID") is not byte[] {Length:16} id || Convert.ToHexString(id)!=key))
                        Error("3.3","idKey","The IDS key and the content set ID disagree.",set.Number);
                }
            }
        }

        PdfCaptureSet ContentSet(Dict set,int index)
        {
            Charge();
            if (Get(set,"Type") is not (null or "SpiderContentSet"))
                Error("4.1","type","Unexpected Web Capture content set type.",set.Number);
            string subtype=file.Name(set.Get("S"));
            bool pages=subtype=="SPS";
            if (!pages && subtype!="SIS")
                Error("4.1","subtype","Expected an SPS page set or SIS image set.",set.Number);
            string id=Identifier(Get(set,"ID"),"4.1",set.Number,"ID") ?? "";
            var elements=Get(set,"O") as object?[] ?? [];
            Charge(elements.Length);
            if (elements.Length==0)
                Error("4.1","objects","Expected an array of indirect content set members.",set.Number);
            object? counts=Get(set,"R");
            if (subtype=="SIS" && (elements.Length==1 ? !file.IntegerValue(counts) :
                counts is not object?[] array || array.Length!=elements.Length))
                Error("4.3","counts","Image counts require a single integer or one array entry per image.",set.Number);
            var members=new List<PdfCaptureObject>();
            for (int i=0;i<elements.Length;i++)
            {
                if (elements[i] is not Reference r || file.Dictionary(r) is not { } target ||
                    (pages ? !pageNumbers.ContainsKey(target) : target.Stream==null || Get(target,"Subtype") is not "Image"))
                {
                    Error(pages ? "4.2" : "4.3","member",pages ?
                        "The page set must reference document pages." : "The image set must reference image XObjects.",set.Number);
                    continue;
                }
                if (!owners.TryAdd(target,index))
                    Error("6","membership","A page or image can belong to only one content set.",r.Id);
                if (pages)
                {
                    int number=pageNumbers[target];
                    members.Add(new(r.Id,number,zoom.TryGetValue(number,out var f) ? f : null,null,null));
                }
                else
                {
                    object? raw=counts is object?[] list ? i<list.Length ? file.Resolve(list[i]) : null : counts;
                    int? declared=file.IntegerValue(raw) ? (int)(double)raw! : null;
                    int? actual=imagePages.TryGetValue(target,out var used) ? used.Count : null;
                    if (declared==null || actual!=null && actual!=declared)
                        Error("4.3","referenceCount","Image reference count must count each referring page once.",r.Id);
                    members.Add(new(r.Id,null,null,declared,actual));
                }
            }

            string? title=null, textId=null;
            if (pages)
            {
                if (Get(set,"T") is byte[] data)
                {
                    Charge(length:data.Length);
                    title=file.CheckedText(data,owner:set.Number);
                }
                else if (Get(set,"T")!=null) Error("4.2","title","Expected a page-set title text string.",set.Number);
                if (Get(set,"TID") is { } tid) textId=Identifier(tid,"4.2",set.Number,"TID");
            }
            return new(set.Number,subtype,id,textId,title,ContentType(set,"4.1"),Date(set,"TS","4.1"),
                members.AsReadOnly(),Sources(set,pages));
        }

        void CheckDirectParent(Dict member)
        {
            if (owners.TryGetValue(member,out int parent))
            {
                foreach (var value in member.Values)
                {
                    Charge();
                    if (value is Reference reference && reference.Id==sets[parent].Number && file.Dictionary(reference)==sets[parent])
                        Error("6","directParent","A page or image cannot point directly at its content set.",member.Number);
                }
            }
        }

        void CheckParent(Dict member)
        {
            if (Get(member,"ID") is not { } raw) return;
            string? id=Identifier(raw,"6",member.Number,"member ID");
            if (id!=null && (!owners.TryGetValue(member,out int parent) || !registrations.Contains((id,parent))))
                Error("6","parent","The object's ID must locate a containing set in the IDS name tree.",member.Number);
        }

    }

    void CountCaptureImages(Dictionary<Dict,List<int>> imagePages,Action charge)
    {
        var scan=new Interpreter.LayerScan { CaptureImages=[] };
        int number=0;
        foreach (var page in pages)
        {
            number++;
            charge();
            scan.CaptureImages.Clear();
            new Interpreter(file,fonts,hidden,page,_=>null).FindPageLayers(scan);
            foreach (var image in scan.CaptureImages)
                if (imagePages.TryGetValue(image,out var used))
                {
                    charge();
                    used.Add(number);
                }
        }
    }
}
