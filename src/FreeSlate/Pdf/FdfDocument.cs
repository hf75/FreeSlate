using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfFdfFlagChange(int? Replace,int Set,int Clear)
{
    public int Apply(int current) => Replace ?? ((current | Set) & ~Clear);
    public bool Present => Replace != null || Set != 0 || Clear != 0;
}

public sealed record PdfFdfField(string Name, IReadOnlyList<string>? Values, string? RichText,
    PdfFdfFlagChange FieldFlags, PdfFdfFlagChange WidgetFlags, IReadOnlyList<string>? Options)
{
    /// <summary>A file specification is metadata only. Opening a field never follows its path.</summary>
    public PdfFdfFileValue? FileValue { get; internal init; }
    public IReadOnlyList<PdfFdfOption>? OptionDetails { get; internal init; }
    public PdfFdfIconFit? IconFit { get; internal init; }
    public IReadOnlyList<string> AppearanceStates { get; internal init; } = [];
    public bool HasActions { get; internal init; }
    public bool HasAppearance { get; internal init; }
    public IReadOnlyList<PdfFdfPageReference> AppearanceReferences { get; internal init; } = [];
    internal Dict Data { get; init; } = new();
}

public sealed record PdfFdfFileValue(string Name,bool Embedded);
public sealed record PdfFdfPageReference(string Name, string? File, string? Appearance = null);
public sealed record PdfFdfTemplate(PdfFdfPageReference Page, bool Rename, IReadOnlyList<PdfFdfField> Fields)
{
    public bool HasFieldSelection { get; internal init; }
}
/// <summary>Application-defined FDF page information. Scalar values are
/// displayed without following references to files or decoding streams.</summary>
public sealed record PdfFdfPageProperty(string Key,string Kind,string? Value);
public sealed record PdfFdfPage(IReadOnlyList<PdfFdfTemplate> Templates)
{
    public bool HasPageInformation { get; internal init; }
    public IReadOnlyList<PdfFdfPageProperty> Information { get; internal init; }=[];
}
public sealed record PdfFdfAnnotation(int Page, string Type, string Name, string Author, string Contents)
{
    /// <summary>The target NM text. The parent can be absent from an FDF submission.</summary>
    public string? ReplyTo { get; init; }
    public string? ReplyType { get; init; }
    internal Dict Data { get; init; } = new();
}
/// <summary>ObjectNumber is zero for a direct, hidden template.</summary>
public sealed record PdfNamedPage(string Name, int? Page, int ObjectNumber, bool Template);

/// <summary>Passive FDF catalog. An annotation's Page is one-based. File names
/// are untrusted metadata. The caller supplies any external data explicitly.</summary>
public sealed partial class PdfFdfDocument
{
    internal readonly PdfFile Source;
    readonly Dict root;
    readonly Dict[] embedded;
    readonly Encoding? encoding;
    long remaining = 32_000_000;
    int objects = 131072;
    int elements = 2_000_000;
    /// <summary>Attachment and file-picker metadata. The 1.7 media type
    /// remains an accepted alias in the corrected PDF 2.0 specification.</summary>
    public const string FileExtension = ".fdf";
    public const string MacFileType = "FDF";
    public const string MediaType = "application/fdf";
    public const string LegacyMediaType = "application/vnd.fdf";

    public static bool IsMediaType(string? value) =>
        System.Net.Http.Headers.MediaTypeHeaderValue.TryParse(value,out var media) &&
        (string.Equals(media.MediaType,MediaType,StringComparison.OrdinalIgnoreCase) ||
         string.Equals(media.MediaType,LegacyMediaType,StringComparison.OrdinalIgnoreCase));

    public string Version => Source.Version;
    public string? File { get; }
    public string Status { get; }
    public IReadOnlyList<PdfFdfField> Fields { get; }
    public IReadOnlyList<PdfFdfPage> Pages { get; }
    public IReadOnlyList<PdfFdfAnnotation> Annotations { get; }
    public int EmbeddedCount => embedded.Length;
    public bool HasScripts => Scripts != null;
    public bool HasDifferences => root.Get("Differences") != null;
    public bool HasEmbeddedForm => EmbeddedStream(Source.Dictionary(root.Get("F"))) != null;
    public IReadOnlyList<string> Identifiers { get; }

    public static PdfFdfDocument Open(Stream input) => new(PdfFile.OpenFdf(input));

    PdfFdfDocument(PdfFile file)
    {
        Source = file;
        root = file.Dictionary(file.Catalog.Get("FDF"))!;
        File = FileName(root.Get("F"));
        Status = StringValue(root,"Status") ?? "";
        Target = StringValue(root,"Target");
        Scripts = ReadScripts();
        if (file.Resolve(root.Get("Differences")) is not (null or Dict { Stream:not null }))
            throw new InvalidDataException("Invalid FDF differences stream.");
        Identifiers = Items(root,"ID").Select(o => file.Resolve(o) is byte[] bytes && bytes.Length <= 65535
            ? Convert.ToHexString(bytes) : throw new InvalidDataException("Invalid FDF file identifier.")).ToArray();
        if (file.Resolve(root.Get("ID")) != null && Identifiers.Count != 2) throw new InvalidDataException("Invalid FDF ID array.");
        if (root.Get("Pages") != null && (root.Get("Fields") != null || root.Get("Status") != null))
            throw new InvalidDataException("FDF pages cannot accompany fields or status.");
        FieldEncoding = file.Resolve(root.Get("Encoding")) switch
        {
            null => "PDFDocEncoding", string name => name, _ => throw new InvalidDataException("Invalid FDF encoding name.")
        };
        encoding = FieldEncoding switch
        {
            "PDFDocEncoding" => null,
            "utf_8" => new UTF8Encoding(false,true),
            "utf_16" => new UnicodeEncoding(true,false,true),
            "Shift_JIS" => Legacy(932), "BigFive" => Legacy(950), "GBK" => Legacy(936), "UHC" => Legacy(949),
            _ => throw new InvalidDataException("Unsupported FDF encoding.")
        };
        Fields = ReadFields(root);
        Annotations = Items(root,"Annots").Select(Annotation).ToArray();
        Pages = Items(root,"Pages").Select(o =>
        {
            var page = Required(o);
            var info = file.Resolve(page.Get("Info"));
            var properties=info==null ? Array.Empty<PdfFdfPageProperty>() : PageInformation(Required(info));
            return new PdfFdfPage(Items(page,"Templates",true).Select(item =>
            {
                var t = Required(item);
                return new PdfFdfTemplate(NamedPage(t.Get("TRef")), Boolean(t,"Rename",true),ReadFields(t))
                    { HasFieldSelection=file.Resolve(t.Get("Fields"))!=null };
            }).ToArray()) { HasPageInformation=info!=null,Information=Array.AsReadOnly(properties) };
        }).ToArray();
        embedded = Items(root,"EmbeddedFDFs").Select(o => EmbeddedStream(Required(o)) ??
            throw new InvalidDataException("Missing embedded FDF.")).ToArray();
    }

    PdfFdfPageProperty[] PageInformation(Dict info)
    {
        if ((elements-=info.Count)<0) throw new InvalidDataException("FDF page information limit.");
        var items=new List<PdfFdfPageProperty>();
        foreach (var (key,raw) in info)
        {
            if ((remaining-=key.Length+1)<0) throw new InvalidDataException("FDF page key limit.");
            if (Source.Resolve(raw) is not { } value) continue;
            items.Add(value switch
            {
                byte[] => new(key,"String",Text(value,false)),
                string => new(key,"Name",Text(value,false)),
                double n => new(key,Source.IsInteger(value) ? "Integer" : "Real",PdfFile.NumberText(n)),
                bool flag => new(key,"Boolean",flag ? "true" : "false"),
                object?[] => new(key,"Array",null),
                Dict d => new(key,d.Stream==null ? "Dictionary" : "Stream",null),
                _ => throw new InvalidDataException("Invalid FDF page information.")
            });
        }
        return items.ToArray();
    }

    internal static Encoding Legacy(int cp) => CodePagesEncodingProvider.Instance.GetEncoding(cp,
        EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback)
        ?? throw new NotSupportedException("FDF encoding unavailable.");

    Dict Required(object? raw)
    {
        if (--objects < 0 || Source.Dictionary(raw) is not { Stream:null } item)
            throw new InvalidDataException("Invalid or excessive FDF dictionaries.");
        return item;
    }

    object?[] Items(Dict d,string key,bool required = false)
    {
        var items = Source.Resolve(d.Get(key));
        if (items == null && !required) return [];
        if (items is not object?[] array || array.Length > 65536 || (elements -= array.Length) < 0)
            throw new InvalidDataException("Expected a bounded FDF array.");
        return array;
    }

    string? FileName(object? raw)
    {
        if (Source.Dictionary(raw) is { } spec) raw = spec.Get("UF") ?? spec.Get("F");
        return raw == null ? null : Text(raw,false);
    }

    PdfFdfPageReference NamedPage(object? raw,string? appearance = null)
    {
        var reference = Required(raw);
        if (Source.Resolve(reference.Get("Name")) is not byte[] key)
            throw new InvalidDataException("Missing FDF page name.");
        return new(Text(key,false),FileName(reference.Get("F")),appearance);
    }

    string Text(object? raw,bool field = true)
    {
        if (Source.Resolve(raw) is not { } value) return "";
        if (value is string name)
        {
            if ((remaining -= name.Length+1) < 0) throw new InvalidDataException("FDF name limit.");
            return name;
        }
        var bytes = value switch
        {
            byte[] data => data,
            Dict { Stream:not null } stream when stream.Get("F") == null => Source.Decode(stream),
            _ => throw new InvalidDataException("Expected an FDF text value.")
        };
        if ((remaining -= bytes.Length+1) < 0 || bytes.Length > 4_194_304)
            throw new InvalidDataException("FDF text limit.");
        if (!field || encoding == null || bytes is [0xfe,0xff,..] or [0xef,0xbb,0xbf,..]) return Source.Text(bytes);
        if (bytes is [0xff,0xfe,..] && encoding.CodePage == 1201)
            return new UnicodeEncoding(false,false,true).GetString(bytes,2,bytes.Length-2);
        return encoding.GetString(bytes);
    }

    PdfFdfFlagChange Flags(Dict d,string key)
    {
        int? Number(string prefix)
        {
            var raw = Source.Resolve(d.Get(prefix+key));
            if (raw == null) return null;
            if (raw is not double v || v < int.MinValue || v > uint.MaxValue || !Source.IsInteger(raw))
                throw new InvalidDataException("Invalid FDF flags.");
            return unchecked((int)(long)v);
        }
        return Number("") is int v ? new(v,0,0) : new(null,Number("Set") ?? 0,Number("Clr") ?? 0);
    }

    IReadOnlyList<PdfFdfField> ReadFields(Dict owner)
    {
        var seen = new HashSet<Dict>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        var all = new List<PdfFdfField>();
        Source.WalkFields(Items(owner,"Fields"), (Prefix:"",Root:true), (raw,_,branch,several) =>
        {
            var d = Required(raw);
            if (!seen.Add(d) || Source.Resolve(d.Get("T")) is not byte[] key)
                throw new InvalidDataException("Invalid FDF field tree.");
            var part = Text(key);
            var name = branch.Root ? part : branch.Prefix+"."+part;
            if (part.Length == 0 || part.Contains('.') || name.Length > 65_536 || (remaining -= name.Length) < 0 ||
                !names.Add(name) || name.Contains('\0'))
                throw new InvalidDataException("Invalid or duplicate FDF field name.");
            string? rich = Source.Resolve(d.Get("RV")) == null ? null : Text(d.Get("RV"),false);
            var details = Source.Resolve(d.Get("Opt")) == null ? null : Items(d,"Opt").Select(Option).ToArray();
            var options = details?.Select(v => v.Text).ToArray();
            var value = Source.Resolve(d.Get("V"));
            PdfFdfFileValue? upload = null;
            if (value is Dict { Stream:null } spec)
            {
                if (Source.Resolve(spec.Get("Type")) is not (null or "Filespec") ||
                    (Source.Resolve(spec.Get("UF")) ?? Source.Resolve(spec.Get("F"))) is not byte[] fileName ||
                    rich!=null)
                    throw new InvalidDataException("Invalid FDF file selection.");
                bool local=EmbeddedStream(spec) is { Stream:not null } stream && Source.Resolve(stream.Get("F"))==null;
                upload=new(Text(fileName,false),local);
            }
            var values = value == null || upload!=null ? null : value is object?[] ?
                Items(d,"V").Select(v => Text(v)).ToArray() : [Text(value)];
            var (states,refs) = Appearances(d);
            foreach (var keyName in new[]{"A","AA"})
                if (Source.Resolve(d.Get(keyName)) is not (null or Dict { Stream:null }))
                    throw new InvalidDataException("Invalid FDF field action dictionary.");
            var field = new PdfFdfField(name,values,rich,Flags(d,"Ff"),Flags(d,"F"),options)
            {
                HasActions = Source.Resolve(d.Get("AA")) != null || Source.Resolve(d.Get("A")) != null,
                FileValue = upload,
                OptionDetails = details, IconFit = IconFit(d), AppearanceStates = states,
                HasAppearance = states.Length != 0, AppearanceReferences = refs, Data = d
            };
            var kids = Items(d,"Kids");
            if (kids.Length == 0 || d.Keys.Any(k => k is not ("T" or "Kids"))) all.Add(field);
            return kids.Length == 0 ? null : (name,false);
        });
        return all.AsReadOnly();
    }

    Dict? EmbeddedStream(Dict? spec)
    {
        if (Source.Dictionary(spec?.Get("EF")) is not { } ef) return null;
        return Source.Dictionary(ef.Get("UF")) ?? Source.Dictionary(ef.Get("F"));
    }

    byte[] Decode(Dict? stream)
    {
        if (stream?.Stream == null || Source.Resolve(stream.Get("F")) != null) throw new InvalidDataException("Missing local FDF stream.");
        return Source.Decode(stream).ToArray();
    }
    /// <summary>Read a local file-select value by field name. Never resolves a file system or network locator.</summary>
    public byte[] ReadFieldFile(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var field = Fields.FirstOrDefault(item=>item.Name==name);
        if (field?.FileValue?.Embedded != true)
            throw new InvalidOperationException("No local file in the selected FDF field.");
        return Decode(EmbeddedStream(Source.Dictionary(field.Data.Get("V"))));
    }

    public byte[] ReadDifferences() => Decode(Source.Dictionary(root.Get("Differences")));
    public byte[] ReadEmbeddedForm() => Decode(EmbeddedStream(Source.Dictionary(root.Get("F"))));

    public PdfFdfDocument OpenEmbedded(int index,string? password = null)
    {
        if ((uint)index >= embedded.Length) throw new ArgumentOutOfRangeException(nameof(index));
        var member = embedded[index];
        byte[] contents = Decode(member);
        if (Source.Resolve(member.Get("EncryptionRevision")) is { } revision)
        {
            if (revision is not 1d || !Source.IsInteger(revision)) throw new NotSupportedException("Unsupported FDF encryption revision.");
            if (password == null) throw new PdfPasswordException();
            contents = Security.DecryptEmbeddedFdf(contents,password);
            if (!contents.AsSpan().StartsWith("%FDF-1.2"u8)) throw new PdfPasswordException();
        }
        using var buffer = new MemoryStream(contents,false);
        return Open(buffer);
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Visible Pages entries refer into the page tree. Hidden
    /// templates are independent and have no page number.</summary>
    public IReadOnlyList<PdfNamedPage> NamedPages
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            return NamedPageEntries().Select(x=>x.Entry).ToList().AsReadOnly();
        }
    }

    IEnumerable<(PdfNamedPage Entry, Dict Body)> NamedPageEntries()
    {
        CheckExtraction();
        foreach (bool template in new[] { false,true })
            foreach (var (key,raw) in file.NamedEntries(template ? "Templates" : "Pages"))
            {
                if (file.Dictionary(raw) is not { Stream:null } item ||
                    file.Name(item.Get("Type")) != (template ? "Template" : "Page") ||
                    (template ? file.Resolve(item.Get("Parent")) != null ||
                        file.Resolve(item.Get("B")) != null || numbers.ContainsKey(item) : !numbers.ContainsKey(item)))
                    throw new InvalidDataException("Invalid named PDF page.");
                yield return (new(file.Text(key), template ? null : numbers[item], item.Number ?? 0, template),item);
            }
    }
}
