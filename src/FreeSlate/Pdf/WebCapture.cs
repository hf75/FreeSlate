using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Names are case sensitive. Settings are descriptive and never
/// loaded as code or used to select an installed converter.</summary>
public sealed record PdfCaptureConverter(string Company,string Product,string Version,string ContentType,
    IReadOnlyList<string> Keys);

public sealed record PdfCaptureSettings(IReadOnlyList<string> GlobalKeys,IReadOnlyList<PdfCaptureConverter> Converters);

/// <summary>One historical request. The captured headers and post body
/// are available only by an explicit call on the source document.</summary>
public sealed record PdfCaptureCommand(int? ObjectNumber,string Url,int Levels,int Flags,bool HasPostData,
    string? ContentType,IReadOnlyList<string> HeaderNames,PdfCaptureSettings? Settings)
{
    internal string? BaseUrl { get; init; }
    internal string SourceEdition { get; init; } = "2.0";
    public bool SameSite => (Flags&1)!=0;
    public bool SamePath => (Flags&2)!=0;
    public bool Submission => HasPostData || (Flags&4)!=0;
    public string Method => HasPostData ? "POST" : "GET";

    /// <summary>Check only the recorded site and path restrictions. No
    /// command authorizes retrieval or causes a network operation.</summary>
    public bool Matches(string url,string? edition=null)
    {
        edition??=SourceEdition;
        var initial=PdfCaptureUrl.Parse(Url,BaseUrl,edition);
        var target=PdfCaptureUrl.Parse(url,initial.Key,edition);
        return (!SameSite || initial.SameSite(target)) && (!SamePath || initial.SamePath(target));
    }
}

/// <summary>Each redirection chain includes the final destination once,
/// whether the PDF specified that shared last URL explicitly or not.</summary>
public sealed record PdfCaptureSource(string Url,IReadOnlyList<IReadOnlyList<string>> Chains,
    string? Checked,string? Expires,int Submission,PdfCaptureCommand? Command)
{
    /// <summary>After the recorded expiration instant this origin
    /// is stale. No expiration stamp leaves the result unknown.</summary>
    public bool? Expired(DateTimeOffset at) =>
        Expires!=null && PdfMetadataDate.Parse(Expires,true)?.UtcTicks is long whenDue
            ? at.UtcDateTime.Ticks>whenDue : null;
}

public sealed record PdfCaptureObject(int ObjectNumber,int? Page,double? PreferredZoom,
    int? ReferenceCount,int? ObservedPages);

public sealed record PdfCaptureSet(int? ObjectNumber,string Type,string IdHex,string? TextIdHex,string? Title,
    string? ContentType,string? Created,IReadOnlyList<PdfCaptureObject> Objects,IReadOnlyList<PdfCaptureSource> Sources);

/// <summary>The document-level Web Capture directory, ISO 32000 14.10.
/// Digital identifier and URL lookups can each return several sets.</summary>
public sealed class PdfWebCapture
{
    readonly Dictionary<string,List<int>> identifiers,urls;
    readonly string edition;
    readonly string? documentBase;
    readonly Dictionary<int,List<int>> imagePages;
    readonly int pageCount;
    internal readonly Dictionary<PdfCaptureCommand,Dict> Payloads=new(ReferenceEqualityComparer.Instance);
    public double? Version { get; }
    public IReadOnlyList<PdfCaptureCommand> Commands { get; }
    public IReadOnlyList<PdfCaptureSet> Sets { get; }
    public IReadOnlyDictionary<int,double> PreferredZoom { get; }
    public IEnumerable<string> Urls => urls.Keys;
    public IEnumerable<string> Identifiers => identifiers.Keys;

    internal PdfWebCapture(string edition,double? version,List<PdfCaptureCommand> commands,List<PdfCaptureSet> sets,
        Dictionary<string,List<int>> urls,Dictionary<string,List<int>> ids,Dictionary<int,double> zoom,
        int pageCount,Dictionary<int,List<int>> imagePages,string? documentBase)
    {
        this.pageCount=pageCount;
        this.imagePages=imagePages;
        this.edition=edition;
        this.documentBase=documentBase;
        Version=version;
        Commands=commands.AsReadOnly();
        Sets=sets.AsReadOnly();
        this.urls=urls;
        identifiers=ids;
        PreferredZoom=zoom.AsReadOnly();
    }

    public IReadOnlyList<PdfCaptureSet> ByIdentifier(ReadOnlySpan<byte> id) =>
        identifiers.TryGetValue(Convert.ToHexString(id),out var values) ? values.Select(i=>Sets[i]).ToArray() : [];

    public IReadOnlyList<PdfCaptureSet> ByUrl(string url,string? baseUrl=null) =>
        urls.TryGetValue(PdfCaptureUrl.Parse(url,baseUrl??documentBase,edition).Key,out var values) ? values.Select(i=>Sets[i]).ToArray() : [];

    /// <summary>Recount the image sets for a new selection of one-based
    /// source pages. Each selected copy contributes one reference per
    /// image used on that page. Remove zero-count entries and empty
    /// sets without mutating the source directory or its objects.</summary>
    public IReadOnlyList<PdfCaptureSet> ImageSetsForPages(IEnumerable<int> pages)
    {
        ArgumentNullException.ThrowIfNull(pages);
        var copies=new int[pageCount+1];
        foreach (int page in pages)
        {
            if (page<1 || page>pageCount) throw new ArgumentOutOfRangeException(nameof(pages));
            copies[page]=checked(copies[page]+1);
        }
        var result=new List<PdfCaptureSet>();
        foreach (var set in Sets)
        {
            if (set.Type!="SIS") continue;
            var members=new List<PdfCaptureObject>();
            foreach (var image in set.Objects)
            {
                if (!imagePages.TryGetValue(image.ObjectNumber,out var used)) continue;
                int count=0;
                foreach (int page in used) count=checked(count+copies[page]);
                if (count>0) members.Add(image with { ReferenceCount=count, ObservedPages=count });
            }
            if (members.Count>0) result.Add(set with { Objects=members.AsReadOnly() });
        }
        return result.AsReadOnly();
    }

    /// <summary>Find a parent by digital ID and actual object membership
    /// when several sets share an ID.</summary>
    public PdfCaptureSet? Parent(ReadOnlySpan<byte> id,int objectNumber) =>
        ByIdentifier(id).FirstOrDefault(set=>set.Objects.Any(o=>o.ObjectNumber==objectNumber));
}

public sealed partial class PdfDocument
{
    PdfWebCapture? capture;
    PdfWebCapture Capture => capture ??= new CaptureReader(this).Read();

    public PdfWebCapture WebCapture
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            return Capture;
        }
    }

    internal void CheckWebCapture() => _=Capture;

    Dict CaptureRecord(PdfCaptureCommand command) => WebCapture.Payloads.TryGetValue(command,out var record)
        ? record : throw new ArgumentException("Expected a Web Capture command from this document.",nameof(command));

    /// <summary>Return captured HTTP header bytes without sending a request.</summary>
    public byte[]? CaptureHeaders(PdfCaptureCommand command) =>
        file.Resolve(CaptureRecord(command).Get("H")) is byte[] data ? (byte[])data.Clone() : null;

    /// <summary>Read the local post body if the PDF includes one.
    /// No external stream is opened, and the result is a detached copy.</summary>
    public byte[]? CapturePost(PdfCaptureCommand command) => file.Resolve(CaptureRecord(command).Get("P")) switch
    {
        byte[] bytes => (byte[])bytes.Clone(),
        Dict { Stream:not null } d when file.Resolve(d.Get("F"))==null => (byte[])file.Decode(d).Clone(),
        _ => null
    };
}
