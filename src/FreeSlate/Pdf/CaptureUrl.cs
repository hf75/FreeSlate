namespace FreeSlate;

/// <summary>A Web Capture name-tree key. Resolution never accesses the
/// network, local paths or the current working directory.</summary>
public sealed record PdfCaptureUrl
{
    public string Scheme { get; }
    public string? Authority { get; }
    public string Host { get; }
    public string Path { get; }
    public string? Query { get; }
    public string Key { get; }

    PdfCaptureUrl(string scheme,string? authority,string host,string path,string? query)
    {
        Scheme=scheme;
        Authority=authority;
        Host=host;
        Path=path;
        Query=query;
        Key=scheme+":"+(authority==null ? "" : "//"+authority)+path+(query==null ? "" : "?"+query);
    }

    /// <summary>Canonicalize an ASCII URL according to 14.10.3.2.
    /// Keep a single encoding pass, including the case of escaped path
    /// bytes. The base, if needed, must itself be an absolute URL.</summary>
    public static PdfCaptureUrl Parse(string url,string? baseUrl=null,string edition="2.0")
    {
        ArgumentNullException.ThrowIfNull(url);
        if (edition is not ("1.7" or "2.0")) throw new ArgumentException("Expected 1.7 or 2.0.",nameof(edition));
        bool legacy=edition=="1.7";
        if (url.Length>1_048_576) throw new InvalidDataException("Capture URL length limit.");
        if (url.IndexOf('#') is >=0 and var fragment) url=url[..fragment];
        if (url.Any(c=>c is <'!' or >'~' or '\\')) throw new FormatException("Expected a single ASCII URL.");
        for (int i=0;i<url.Length;i++)
            if (url[i]=='%' && (i+2>=url.Length || !char.IsAsciiHexDigit(url[i+1]) || !char.IsAsciiHexDigit(url[i+2])))
                throw new FormatException("Invalid percent escape in capture URL.");
        int q=url.IndexOf('?');
        string? query=q<0 ? null : url[(q+1)..];
        if (q>=0) url=url[..q];
        int colon=url.AsSpan().IndexOfAny(':','/');
        string? scheme=null;
        if (colon>=0 && url[colon]==':')
        {
            scheme=url[..colon].ToLowerInvariant();
            if (scheme.Length==0 || !char.IsAsciiLetter(scheme[0]) ||
                !scheme.All(c=>char.IsAsciiLetterOrDigit(c) || c is '+' or '-' or '.'))
                throw new FormatException("Invalid capture URL scheme.");
            url=url[(colon+1)..];
        }
        PdfCaptureUrl? basis=null;
        if (scheme==null)
        {
            if (baseUrl==null) throw new FormatException("A relative URL needs a base URL.");
            basis=Parse(baseUrl,null,edition);
            scheme=basis.Scheme;
        }
        string? authority=null;
        string host="";
        if (url.StartsWith("//",StringComparison.Ordinal))
        {
            int slash=url.IndexOf('/',2);
            string raw=slash<0 ? url[2..] : url[2..slash];
            url=slash<0 ? "" : url[slash..];
            (authority,host)=Network(raw,scheme);
        }
        else if (basis!=null)
        {
            authority=basis.Authority;
            host=basis.Host;
            string basePath=basis.Path;
            // RFC 1808 treats the parameter part separately from the
            // path. In RFC 3986 a semicolon belongs to the path.
            if (url.Length==0)
            {
                url=basePath;
                query ??= basis.Query;
            }
            else if (!url.StartsWith('/'))
            {
                if (legacy && basePath.IndexOf(';') is >=0 and var param) basePath=basePath[..param];
                if (legacy && url.StartsWith(';')) url=basePath+url;
                else
                {
                    int last=basePath.LastIndexOf('/');
                    url=(last<0 && authority!=null ? "/" : basePath[..(last+1)])+url;
                }
            }
        }
        if (scheme is "http" or "https" or "ftp" && host.Length==0)
            throw new FormatException("A web or FTP URL requires a host.");
        string parameters="";
        if (legacy && url.IndexOf(';') is >=0 and var split)
        {
            parameters=url[split..];
            url=url[..split];
        }
        string path=RemoveDots(url,legacy)+parameters;
        return new(scheme,authority,host,path,query);
    }

    static (string Authority,string Host) Network(string raw,string scheme)
    {
        int split=raw.LastIndexOf('@')+1;
        string user=raw[..split];
        string host=raw[split..], port="";
        int colon;
        if (host.StartsWith('['))
        {
            int close=host.IndexOf(']');
            if (close<2 || close+1<host.Length && host[close+1]!=':')
                throw new FormatException("Invalid bracketed host.");
            colon=close+1<host.Length ? close+1 : -1;
        }
        else colon=host.IndexOf(':');
        if (colon>=0)
        {
            string digits=host[(colon+1)..];
            if (!digits.All(char.IsAsciiDigit)) throw new FormatException("Expected a numeric URL port.");
            string normalized=digits.TrimStart('0');
            if (!(scheme=="http" && normalized=="80" || scheme=="ftp" && normalized=="21"))
                port=host[colon..];
            host=host[..colon];
        }
        host=host.ToLowerInvariant();
        if (scheme=="file" && host=="localhost") host="";
        return (user+host+port,host);
    }

    static string RemoveDots(string path,bool legacy)
    {
        if (path.Length==0 || !path.Contains('.')) return path;
        bool absolute=path[0]=='/';
        var output=new List<string>();
        int start=absolute ? 1 : 0;
        while (true)
        {
            int end=path.IndexOf('/',start);
            string piece=end<0 ? path[start..] : path[start..end];
            bool dot=piece==".";
            if (piece=="..")
            {
                if (output.Count>0 && output[^1]!="..")
                {
                    output.RemoveAt(output.Count-1);
                    dot=true;
                }
                else dot=!legacy;
            }
            if (!dot) output.Add(piece);
            else if (end<0) output.Add("");
            if (end<0) break;
            start=end+1;
        }
        return (absolute ? "/" : "")+string.Join('/',output);
    }

    public bool SameSite(PdfCaptureUrl other) => Host.Equals(other.Host,StringComparison.OrdinalIgnoreCase);

    public bool SamePath(PdfCaptureUrl other) => Scheme==other.Scheme &&
        string.Equals(Authority,other.Authority,StringComparison.OrdinalIgnoreCase) &&
        other.Path.AsSpan().StartsWith(Path.AsSpan(0,Path.LastIndexOf('/')+1),StringComparison.Ordinal);

    public override string ToString() => Key;
}
