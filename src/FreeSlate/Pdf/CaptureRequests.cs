using System.Text;
using System.Text.Json;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Data for a complete Web Capture set in an incremental revision.
/// Supply either one-based page numbers (in original order) or image XObject
/// numbers. Original source and text bytes are used only to calculate IDs.</summary>
public sealed record PdfCaptureEdit
{
    /// <summary>Omit to register a new set. Supply an existing indirect
    /// content set to replace it, or use Remove to detach that set.</summary>
    public int? ExistingSet { get; init; }
    public bool Remove { get; init; }
    public IReadOnlyList<int>? Pages { get; init; }
    public IReadOnlyList<int>? Images { get; init; }
    public byte[]? Data { get; init; }
    public bool PdfSource { get; init; }
    public IReadOnlyList<byte[]>? AuxiliaryIdentifiers { get; init; }
    public byte[]? Text { get; init; }
    public string? Title { get; init; }
    public string? ContentType { get; init; }
    public DateTimeOffset? Created { get; init; }
    public IReadOnlyList<PdfCaptureOrigin>? Sources { get; init; }
    /// <summary>Optional page-local factors. Unspecified factors remain unchanged.</summary>
    public IReadOnlyDictionary<int,double>? PreferredZoom { get; init; }
}

/// <summary>One known origin of the same captured resource. Each chain
/// starts with the requested URL. A common final URL can be omitted.</summary>
public sealed record PdfCaptureOrigin(string Url)
{
    public IReadOnlyList<IReadOnlyList<string>>? Redirects { get; init; }
    /// <summary>Optional independently calculated resource ID, checked
    /// before combining this origin with the others in the same set.</summary>
    public byte[]? Identifier { get; init; }
    public DateTimeOffset? Checked { get; init; }
    public DateTimeOffset? Expires { get; init; }
    public int? Submission { get; init; }
    public PdfCaptureRequest? Command { get; init; }
    public int? ExistingCommand { get; init; }
}

/// <summary>A historical command to record. Headers, posted data and
/// settings are stored in the PDF. This API never performs the request.</summary>
public sealed record PdfCaptureRequest(string Url)
{
    public int Levels { get; init; } = 1;
    public int Flags { get; init; }
    public byte[]? Post { get; init; }
    public string? PostType { get; init; }
    public byte[]? Headers { get; init; }
    public PdfCaptureConfiguration? Settings { get; init; }
}

/// <summary>Local dictionaries of settings. Use JSON objects with PDF name
/// keys. JSON strings are encoded as PDF text strings. References cannot
/// cross the serialized settings dictionary.</summary>
public sealed record PdfCaptureConfiguration(JsonElement? Global=null,
    IReadOnlyDictionary<string,JsonElement>? Converters=null);

public sealed partial class PdfDocument
{
    sealed partial class CaptureWriter
    {
        readonly Dictionary<PdfCaptureRequest,Reference> recorded=new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<PdfCaptureConfiguration,Reference> configurations=new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<int,Reference> commandIds=[];
        readonly List<object> commands=[];
        string? baseUrl;

        void ReadHistory(Dict info)
        {
            if (file.Resolve(info.Get("V")) is not 1d)
                throw new InvalidDataException("Unknown Web Capture history version.");
            if (file.Resolve(info.Get("C")) is not { } raw) return;
            if (raw is not object?[] prior) throw new InvalidDataException("Invalid Web Capture history.");
            foreach (var item in prior)
            {
                Charge();
                if (item is not Reference r || file.Dictionary(r) is not { Stream:null })
                    throw new InvalidDataException("Invalid Web Capture command.");
                commandIds.TryAdd(r.Id,r);
                commands.Add(r);
            }
        }

        static byte[] Stamp(DateTimeOffset time)
        {
            if (time.Ticks%TimeSpan.TicksPerSecond!=0)
                throw new ArgumentException("Capture timestamps require whole seconds.");
            return InfoStamp(time.UtcDateTime);
        }

        byte[] ContentType(string value)
        {
            Charge(value.Length);
            if (value.Any(c=>c>=128) || !MediaContentType.TryParse(value,out _))
                throw new ArgumentException("Expected an ASCII MIME content type.");
            return Encoding.ASCII.GetBytes(value);
        }

        byte[] Address(string url,HashSet<string>? aliases=null)
        {
            if (string.IsNullOrEmpty(url) || url.Any(c=>c<'!' || c>'~'))
                throw new ArgumentException("Expected a non-empty ASCII URL.");
            Charge(url.Length);
            int first=url.AsSpan().IndexOfAny(":/?#");
            if (baseUrl!=null && (first<0 || url[first]!=':')) Charge(baseUrl.Length);
            string key=PdfCaptureUrl.Parse(url,baseUrl,edition).Key;
            Charge(key.Length);
            aliases?.Add(key);
            return Encoding.ASCII.GetBytes(url);
        }

        object Sources(IReadOnlyList<PdfCaptureOrigin> origins,bool pages,byte[] id,HashSet<string> aliases)
        {
            var entries=new List<object>();
            foreach (var source in origins)
            {
                Charge();
                ArgumentNullException.ThrowIfNull(source);
                if (source.Identifier is { } original && !original.AsSpan().SequenceEqual(id))
                    throw new ArgumentException("Cannot combine origins with different Web Capture identifiers.");
                byte[] url=Address(source.Url,aliases);
                var fields=new Dict { ["AU"]=url };
                if (source.Redirects is { } redirects)
                {
                    if (redirects.Count==0) throw new ArgumentException("Missing capture redirection chains.");
                    var paths=new List<object>();
                    foreach (var chain in redirects)
                    {
                        Charge();
                        if (chain is not { Count:>0 }) throw new ArgumentException("Empty capture redirection chain.");
                        paths.Add(chain.Select(step=>(object)Address(step,aliases)).ToArray());
                    }
                    fields["AU"]=new Dict { ["U"]=url, ["C"]=paths.ToArray() };
                }
                if (source.Checked is { } check) fields["TS"]=Stamp(check);
                if (source.Expires is { } expiry) fields["E"]=Stamp(expiry);
                if (!pages && (source.Submission!=null || source.Command!=null || source.ExistingCommand!=null))
                    throw new ArgumentException("Image sources cannot carry page commands or submission codes.");
                if (source.Submission is { } code)
                {
                    if (code is <0 or >2) throw new ArgumentOutOfRangeException(nameof(source.Submission));
                    fields["S"]=code;
                }
                if (source.ExistingCommand is { } number)
                {
                    if (source.Command!=null || !commandIds.TryGetValue(number,out var r))
                        throw new ArgumentException("Expected one command already recorded in the source history.");
                    fields["C"]=r;
                }
                else if (source.Command!=null) fields["C"]=Command(source.Command);
                entries.Add(fields);
            }
            return entries.Count==1 ? entries[0] : entries.ToArray();
        }

        Reference Command(PdfCaptureRequest command)
        {
            if (recorded.TryGetValue(command,out var existing)) return existing;
            if (command.Levels<1 || command.Flags is <0 or >7 || command.Post==null && command.PostType!=null)
                throw new ArgumentException("Invalid Web Capture request options.");
            var d=new Dict { ["URL"]=Address(command.Url) };
            if (command.Levels!=1) d["L"]=command.Levels;
            if (command.Flags!=0) d["F"]=command.Flags;
            if (command.Post is { } data)
            {
                Charge(data.Length);
                d["P"]=data.Length<=32767 ? data : plan.Add(new Dict { Stream=data });
            }
            if (command.PostType is { } type) d["CT"]=ContentType(type);
            if (command.Headers is { } headers)
            {
                Charge(headers.Length);
                if (!TryCaptureHeaders(headers,[],()=>Charge()))
                    throw new ArgumentException("Each HTTP header must have a field name and end with CR LF.");
                d["H"]=headers;
            }
            if (command.Settings is { } settings)
            {
                if (!configurations.TryGetValue(settings,out var root))
                {
                    var config=new Dict();
                    if (settings.Global is { } global) config["G"]=ParameterDictionary(global,0);
                    if (settings.Converters!=null)
                    {
                        var specific=new Dict();
                        foreach (var (key,parameters) in settings.Converters)
                        {
                            Charge(key.Length);
                            if (!CaptureConverterKey(key,out _)) throw new ArgumentException("Invalid capture converter name.");
                            specific.Add(key,ParameterDictionary(parameters,0));
                        }
                        config["C"]=specific;
                    }
                    configurations.Add(settings,root=plan.Add(config));
                }
                d["S"]=root;
            }
            var reference=plan.Add(d);
            recorded.Add(command,reference);
            commands.Add(reference);
            return reference;
        }

        Dict ParameterDictionary(JsonElement value,int depth)
        {
            if (value.ValueKind!=JsonValueKind.Object) throw new ArgumentException("Expected capture setting parameters.");
            var dictionary=new Dict();
            foreach (var pair in value.EnumerateObject())
            {
                string key=pair.Name;
                Charge(key.Length);
                dictionary.Add(key,Value(pair.Value,depth+1));
            }
            return dictionary;
        }

        object? Value(JsonElement value,int depth)
        {
            Charge();
            if (depth>48) throw new InvalidDataException("Web Capture parameter nesting limit.");
            switch (value.ValueKind)
            {
                case JsonValueKind.Object: return ParameterDictionary(value,depth);
                case JsonValueKind.Array: return value.EnumerateArray().Select(v=>Value(v,depth+1)).ToArray();
                case JsonValueKind.String:
                    var bytes=PdfFile.TextBytes(value.GetString()!);
                    Charge(bytes.Length);
                    return bytes;
                case JsonValueKind.True:
                case JsonValueKind.False: return value.GetBoolean();
                case JsonValueKind.Null: return null;
                case JsonValueKind.Number:
                    double n=value.GetDouble();
                    if (!double.IsFinite(n)) throw new ArgumentException("Invalid capture setting number.");
                    return n;
                default: throw new ArgumentException("Unsupported capture setting.");
            }
        }
    }
}
