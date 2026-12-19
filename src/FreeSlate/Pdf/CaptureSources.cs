using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class CaptureReader
    {
        IReadOnlyList<PdfCaptureSource> Sources(Dict set,bool pages)
        {
            var result=new List<PdfCaptureSource>();
            var raw=Get(set,"SI");
            var list=raw is object?[] items ? items : [raw];
            if (list.Length==0) Error("5.1","source","The SI array must contain a source.",set.Number);
            foreach (var item in list)
            {
                Charge();
                if (file.Resolve(item) is not Dict { Stream:null } source)
                {
                    Error("5.1","source","Expected a source information dictionary.",set.Number);
                    continue;
                }
                int? owner=source.Number ?? set.Number;
                int submission=0;
                if (Get(source,"S") is { } code)
                {
                    if (!pages || !file.IntegerValue(code) || (double)code>2)
                        Error("5.1","submission","Only page sources may contain a submission code, from 0 to 2.",owner);
                    else submission=(int)(double)code;
                }
                PdfCaptureCommand? command=null;
                if (Get(source,"C")!=null)
                {
                    if (!pages) Error("5.1","sourceCommand","An image source cannot include a retrieval command.",owner);
                    else command=Command(source.Get("C"),owner,"5.1");
                }
                var address=Get(source,"AU");
                var alias=address as Dict;
                string? url=Ascii(alias==null ? address : Get(alias,"U"));
                string? key=Canonical(url);
                if (key==null || alias?.Stream!=null)
                    Error(alias==null ? "5.1" : "5.2","address","Expected an ASCII source or destination URL.",owner);
                var chains=new List<IReadOnlyList<string>>();
                if (alias!=null && Get(alias,"C") is { } redirects)
                {
                    if (redirects is not object?[] {Length:>0} paths)
                        Error("5.2","aliases","Expected one or more redirection chains.",owner);
                    else foreach (var path in paths)
                    {
                        Charge();
                        if (file.Resolve(path) is not object?[] {Length:>0} entries)
                        {
                            Error("5.2","aliases","A redirect chain must be an array of URLs.",owner);
                            continue;
                        }
                        var chain=new List<string>();
                        string? last=null;
                        foreach (var step in entries)
                        {
                            Charge();
                            string? location=Ascii(file.Resolve(step));
                            if ((last=Canonical(location))==null)
                                Error("5.2","redirect","A redirect must be an ASCII URL.",owner);
                            else chain.Add(location!);
                        }
                        if (last!=key && url!=null) chain.Add(url);
                        chains.Add(chain.AsReadOnly());
                    }
                }
                result.Add(new(url ?? "",chains.AsReadOnly(),Date(source,"TS","5.1"),Date(source,"E","5.1"),submission,command));
            }
            return result.AsReadOnly();
        }

        PdfCaptureCommand? Command(object? raw,int? parent,string clause)
        {
            if (raw is not Reference r || file.Dictionary(r) is not { Stream:null } d)
            {
                Error(clause,"command","A capture command must be an indirect dictionary.",parent);
                return null;
            }
            if (commands.TryGetValue(d,out var prior)) return prior;
            string? url=Ascii(Get(d,"URL"));
            if (Canonical(url)==null) Error("5.3","url","Expected an ASCII initial URL.",r.Id);
            int depth=1,flags=0;
            if (Get(d,"L") is { } levels)
            {
                if (!file.IntegerValue(levels,1)) Error("5.3","levels","Expected a positive integer retrieval depth.",r.Id);
                else depth=(int)(double)levels;
            }
            if (Get(d,"F") is { } field)
            {
                if (!file.IntegerValue(field) || (double)field>7)
                    Error("5.3","flags","Only the SameSite, SamePath and Submit flags are defined.",r.Id);
                else flags=(int)(double)field;
            }
            var posted=Get(d,"P");
            bool post=posted is byte[] or Dict {Stream:not null};
            if (posted!=null && !post) Error("5.3","post","Expected posted data as a string or stream.",r.Id);
            if (!post && Get(d,"CT")!=null)
                Error("5.3","postType","A content type requires posted data.",r.Id);
            string? ct=ContentType(d,"5.3") ?? (post ? "application/x-www-form-urlencoded" : null);
            var headers=HeaderNames(d);
            var settings=Settings(d);
            return commands[d]=new(r.Id,url ?? "",depth,flags,post,ct,headers,settings)
                { BaseUrl=baseUrl, SourceEdition=file.Version=="2.0" ? "2.0" : "1.7" };
        }

        IReadOnlyList<string> HeaderNames(Dict d)
        {
            var result=new List<string>();
            if (Get(d,"H") is not { } raw) return result;
            if (raw is byte[] data)
            {
                Charge(length:data.Length);
                if (TryCaptureHeaders(data,result,()=>Charge())) return result.AsReadOnly();
            }
            Error("5.3","headers","Expected request headers with a CR LF after each field.",d.Number);
            return result.AsReadOnly();
        }
    }

    static bool TryCaptureHeaders(byte[] data,List<string> names,Action charge)
    {
        int start=0;
        while (start<data.Length)
        {
            charge();
            int end=Array.IndexOf(data,(byte)13,start);
            if (end<=start || end+1>=data.Length || data[end+1]!=10) return false;
            for (int i=start;i<end;i++)
                if (data[i] is <32 and not 9 or 127) return false;
            if (data[start] is not (9 or 32) || names.Count==0)
            {
                int colon=Array.IndexOf(data,(byte)':',start,end-start);
                if (colon<=start) return false;
                for (int i=start;i<colon;i++)
                {
                    char c=(char)data[i];
                    if (!char.IsAsciiLetterOrDigit(c) && !"!#$%&'*+-.^_\u0060|~".Contains(c)) return false;
                }
                names.Add(Encoding.ASCII.GetString(data,start,colon-start));
            }
            start=end+2;
        }
        return true;
    }
}
