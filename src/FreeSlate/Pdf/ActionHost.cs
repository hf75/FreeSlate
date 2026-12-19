using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Names only. The handler is not given document data until it opts in.</summary>
public sealed record PdfActionNotice(string Type, string Trigger, int Page, int? AnnotationIndex, int? ObjectNumber);

/// <summary>Host boundary for non-local action types. An application must authorise
/// each request and confine its own handling of untrusted data. Returning false
/// blocks that action and its descendants. Siblings remain independent.</summary>
public interface IPdfActionHost
{
    bool Allow(PdfActionNotice action);
    bool Handle(PdfActionRequest request);
}

public sealed record PdfEmbeddedTarget(string Relation, string? Name, int? PageIndex, string? PageName,
    int? AnnotationIndex, string? AnnotationName)
{
    /// <summary>Original N and P byte strings. Match these directly in the corresponding name trees.</summary>
    public ReadOnlyMemory<byte>? NameKey { get; internal init; }
    public ReadOnlyMemory<byte>? PageKey { get; internal init; }
}

public enum PdfLaunchKind { Document, Pdf, Application }

/// <summary>Inert parameters. Byte strings retain the original platform bytes
/// independently of their best-effort display strings.</summary>
public sealed record PdfLaunchTarget(string Platform, string File, string Directory, string Operation, string Parameters)
{
    public ReadOnlyMemory<byte>? FileBytes { get; internal init; }
    public ReadOnlyMemory<byte>? DirectoryBytes { get; internal init; }
    public ReadOnlyMemory<byte>? ParameterBytes { get; internal init; }
    public bool? NewWindow { get; internal init; }
}

/// <summary>Remote page numbers on the wire start at zero. Destination.Page
/// uses the same one-based convention as a local PdfDestination.</summary>
public sealed record PdfActionRequest(PdfActionNotice Action)
{
    public string? File { get; internal init; }
    public string? Address { get; internal init; }
    public bool? NewWindow { get; internal init; }
    public PdfDestination? Destination { get; internal init; }
    public string? DestinationName { get; internal init; }
    public bool LegacyName { get; internal init; }
    /// <summary>Binary name-tree key. DestinationName is only its display form.</summary>
    public ReadOnlyMemory<byte>? DestinationKey { get; internal init; }
    public PdfStructureView? StructureView { get; internal init; }
    public ReadOnlyMemory<byte> StructureId { get; internal init; }
    public IReadOnlyList<PdfEmbeddedTarget> Targets { get; internal init; } = [];
    public IReadOnlyList<PdfLaunchTarget> Platforms { get; internal init; } = [];
    internal bool PreferLaunchFile { get; init; }
    internal ReadOnlyMemory<byte>? LaunchFileBytes { get; init; }

    /// <summary>Select parameters for a target independently identified by a host.
    /// No executable, shell, printer or document is invoked. Only the Windows
    /// parameter dictionary has a defined format in either edition.</summary>
    public PdfLaunchTarget? SelectLaunchTarget(string platform,PdfLaunchKind kind)
    {
        if (Action.Type!="Launch") return null;
        if (!Enum.IsDefined(kind)) throw new ArgumentOutOfRangeException(nameof(kind));
        PdfLaunchTarget? standard=File is { Length:>0 }
            ? new("F",File,"","open","") { FileBytes=LaunchFileBytes } : null;
        PdfLaunchTarget? specific=platform=="Win" ? Platforms.FirstOrDefault(p=>p.Platform=="Win") : null;
        var selected=PreferLaunchFile ? standard ?? specific : specific ?? standard;
        if (selected==null || selected.File.Length==0) return null;
        if (kind==PdfLaunchKind.Application) return selected with { Operation="launch" };
        if (selected.Operation is not ("open" or "print")) return null;
        return selected with { Parameters="", ParameterBytes=null, NewWindow=kind==PdfLaunchKind.Pdf ? NewWindow : null };
    }

    public string? Name { get; internal init; }
    public int? Index { get; internal init; }
    public int? BeadIndex { get; internal init; }
    public int Flags { get; internal init; }
    public bool FieldsSpecified { get; internal init; }
    public string? CharSet { get; internal init; }
    public PdfFormPoint? Click { get; internal init; }
    public IReadOnlyList<string> Fields { get; internal init; } = [];
    public string? Script { get; internal init; }
    public PdfMediaCommand? Media { get; internal init; }
}

public sealed record PdfMediaCommand(int? TargetObject, int? InstanceObject, string Operation,
    string? Title, string? View, int? ViewIndex, double Volume, bool Synchronous, bool Repeat, bool Mix,
    IReadOnlyList<object?> Arguments)
{
    internal Dict? Source { get; init; }
    internal object? DocumentIdentity { get; init; }
}

public sealed partial class PdfDocument
{
    // Never use a document-supplied path with File, Process, a network client
    // or a script engine. Even decoding an embedded program is opt-in.
    sealed record ActionRoute(IPdfActionHost Host, string Trigger, int? Annotation, string? ClickUri = null, PdfPointerPosition? Position = null);
    bool inActionCallback;

    public PdfActionResult DispatchAction(int page, int? annotationIndex, string trigger, IPdfActionHost host) =>
        DispatchAction(page,annotationIndex,trigger,host,default);

    /// <summary>Observe cancellation between actions and roll back local
    /// form, layer and visibility edits. Host actions cannot be undone.</summary>
    public PdfActionResult DispatchAction(int page,int? annotationIndex,string trigger,IPdfActionHost host,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(host);
        return DispatchOwner(page,annotationIndex,trigger,new(host,trigger,annotationIndex),cancellationToken);
    }

    public PdfActionResult DispatchDocumentAction(string trigger, IPdfActionHost host, int currentPage = 1) =>
        DispatchDocumentAction(trigger,host,currentPage,default);

    public PdfActionResult DispatchDocumentAction(string trigger,IPdfActionHost host,int currentPage,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(host);
        return DispatchCatalog(trigger,currentPage,new(host,trigger,null),cancellationToken);
    }

    bool HasRenditionTarget(Dict action)
    {
        if (file.Resolve(action.Get("AN")) is not { } target) return false;
        return action.Get("AN") is Reference && target is Dict { Stream:null } screen &&
            file.Name(screen.Get("Subtype"))=="Screen" && screen.Get("P") is Reference &&
            file.Dictionary(screen.Get("P")) is { Stream:null } page && numbers.ContainsKey(page) &&
            file.Array(page.Get("Annots")).Any(item=>file.Dictionary(item)==screen);
    }

    bool CheckRichCommand(Dict action)
    {
        if (action.Get("TA") is not Reference || file.Dictionary(action.Get("TA")) is not { Stream:null } annotation ||
            file.Name(annotation.Get("Subtype"))!="RichMedia" ||
            file.Dictionary(action.Get("CMD")) is not { Stream:null } command ||
            file.Resolve(command.Get("Type")) is not (null or "RichMediaCommand") ||
            file.Resolve(command.Get("C")) is not byte[] name || string.IsNullOrWhiteSpace(file.Text(name))) return false;
        if (file.Resolve(action.Get("TI")) is not { } target) return true;
        int remaining=100_000;
        return action.Get("TI") is Reference && target is Dict { Stream:null } instance &&
            file.ContainsMediaInstance(annotation,instance,()=>
            {
                if (--remaining<0) throw new InvalidDataException("PDF media instance limit.");
            });
    }

    bool OfferAction(ActionRoute? route, int page, Dict d, string kind, bool next)
    {
        if (route == null || inActionCallback || !AccessRights.CanCopy) return false;
        if (kind is not ("GoToR" or "GoToE" or "Launch" or "Thread" or "URI" or "Sound" or "Movie" or "Named" or
            "SubmitForm" or "ImportData" or "Rendition" or "GoTo3DView" or "JavaScript" or "RichMediaExecute")) return false;
        if (file.IgnoreLegacyMedia(kind)) return false;
        if (kind == "Launch" && file.Suppresses(Pdf20ReadingPolicy.IgnorePlatformActionTargets) &&
            d.Get("F") == null) return false;
        if (kind == "ImportData" && !AccessRights.CanFillForms) return false;
        var notice = new PdfActionNotice(kind,next ? "Next" : route.Trigger,page,route.Annotation,d.Number);
        inActionCallback = true;
        try
        {
            if (!route.Host.Allow(notice)) return false;
            string? uri=next ? null : route.ClickUri;
            if (kind=="URI" && route.Position is { } point && route.Annotation is int at)
            {
                var entries=file.Array(Page(page).Page.Get("Annots"));
                if ((uint)at>=(uint)entries.Length || file.Dictionary(entries[at]) is not { } item) return false;
                uri=MappedUri(new(page,at),item,d,point);
                if (uri==null) return false;
            }
            if (kind=="Rendition" && (file.Resolve(d.Get("AN"))!=null || file.Resolve(d.Get("OP")) is >= 0d and <= 4d)
                && !HasRenditionTarget(d)) return false;
            if (kind=="RichMediaExecute" && !CheckRichCommand(d)) return false;
            var request = ActionRequest(notice,d,uri);
            if (request == null) return false;
            if (kind == "SubmitForm" && (request.Flags & 16) != 0 && route.Position is { } pos && route.Annotation is int index)
                request = request with { Click = FormPoint(page,index,pos) };
            if (kind=="Rendition")
            {
                if (file.Resolve(d.Get("JS")) is { } program && route.Host.Allow(notice with { Type="JavaScript" }))
                    request=request with { Script=ScriptText(program) };
                if (request.Script==null)
                {
                    var op=file.Resolve(d.Get("OP"));
                    if (!file.IntegerValue(op) || op is > 4d || op is 0d or 4d && file.Dictionary(d.Get("R"))==null)
                        return false;
                }
            }
            return route.Host.Handle(request);
        }
        finally { inActionCallback = false; }
    }

    string? ScriptText(object? raw)
    {
        byte[]? bytes = file.Resolve(raw) switch
        {
            byte[] data => data,
            Dict { Stream: not null } stream when stream.Get("F") == null => file.Decode(stream),
            _ => null
        };
        if (bytes == null) return null;
        if (bytes.Length > 1_048_576) throw new InvalidDataException("PDF script size limit.");
        return file.Text(bytes);
    }

    PdfActionRequest? ActionRequest(PdfActionNotice notice, Dict d, string? clickUri)
    {
        string kind = notice.Type;
        object? Get(string name) => file.Resolve(d.Get(name));
        int? Index(object? o) => file.IntegerValue(o) ? (int)(double)o! : null;
        int budget = 1_048_576;
        string Read(object? o)
        {
            var text = o as string ?? file.Text(o);
            if ((budget -= text.Length+1)<0) throw new InvalidDataException("PDF action data limit.");
            return text;
        }
        ReadOnlyMemory<byte>? Bytes(object? data)
        {
            if (data is not byte[] bytes) return null;
            if ((budget-=bytes.Length+1)<0) throw new InvalidDataException("PDF action data limit.");
            return bytes.ToArray();
        }
        string? Spec(object? raw)
        {
            if (raw is Dict spec) raw = file.Resolve(spec.Get("UF")) ?? file.Resolve(spec.Get("F"));
            return raw == null ? null : Read(raw);
        }
        var result = new PdfActionRequest(notice);
        switch (kind)
        {
            case "Named": return result with { Name = file.Name(d.Get("N")) };
            case "URI":
                var address = clickUri ?? ActionUri(file,d);
                return address == null ? null : result with { Address = address };
            case "JavaScript":
                string? code = ScriptText(d.Get("JS"));
                return code == null ? null : result with { Script = code };
            case "Thread":
                if (Get("F") is not (byte[] or Dict { Stream:null }) ||
                    Get("D") is not byte[] && Index(Get("D"))==null ||
                    Get("B")!=null && Index(Get("B"))==null) return null;
                return result with { File = Spec(Get("F")), Index = Index(Get("D")), BeadIndex = Index(Get("B")),
                    Name = Get("D") is byte[] ? Read(Get("D")) : null };
            case "Launch":
                var platforms = new List<PdfLaunchTarget>();
                string[] platformKeys = file.Suppresses(Pdf20ReadingPolicy.IgnorePlatformActionTargets)
                    ? [] : ["Win","Mac","Unix"];
                foreach (var key in platformKeys)
                    if (Get(key) is Dict { Stream:null } platform && file.Resolve(platform.Get("F")) is byte[] filename)
                    {
                        var directory=file.Resolve(platform.Get("D"));
                        var launchOperation=file.Resolve(platform.Get("O"));
                        var arguments=file.Resolve(platform.Get("P"));
                        if (directory is not (null or byte[]) || arguments is not (null or byte[]) ||
                            launchOperation is not (null or byte[])) continue;
                        platforms.Add(new(key,Read(filename),Read(directory),launchOperation==null ? "open" : Read(launchOperation),Read(arguments))
                            { FileBytes=Bytes(filename), DirectoryBytes=Bytes(directory), ParameterBytes=Bytes(arguments) });
                    }
                var launch=Get("F");
                if (launch is Dict specification)
                    launch=file.Resolve(specification.Get("UF")) ?? file.Resolve(specification.Get("F"));
                if (platforms.Count==0 && launch is not byte[]) return null;
                return result with { File=launch is byte[] ? Read(launch) : null, NewWindow=Get("NewWindow") as bool?,
                    Platforms=platforms, PreferLaunchFile=file.Version=="2.0", LaunchFileBytes=Bytes(launch) };
            case "GoToR" or "GoToE":
                var path = new List<PdfEmbeddedTarget>();
                var seen = new HashSet<Dict>();
                if (Get("F") is not (null or byte[] or Dict { Stream:null }) || Get("NewWindow") is not (null or bool) ||
                    Get("F")==null && (kind=="GoToR" || Get("T")==null)) return null;
                if (kind == "GoToE")
                    for (var target=Get("T");target!=null;)
                    {
                        if (target is not Dict { Stream:null } t) return null;
                        if (path.Count==65_536 || !seen.Add(t)) throw new InvalidDataException("PDF embedded target limit.");
                        object? r=file.Resolve(t.Get("R")), name=file.Resolve(t.Get("N"));
                        object? p=file.Resolve(t.Get("P")), a=file.Resolve(t.Get("A"));
                        if (!file.ValidEmbeddedStep(r,name,p,a)) return null;
                        path.Add(new((string)r!,name==null ? null : Read(name),
                            Index(p),p is byte[] ? Read(p) : null,Index(a),a is byte[] ? Read(a) : null)
                            { NameKey=Bytes(name), PageKey=Bytes(p) });
                        target=file.Resolve(t.Get("T"));
                    }
                var dest = Get("D");
                var view = dest is object?[] { Length: >= 2 } values && Index(file.Resolve(values[0])) is int n && n<int.MaxValue
                    ? RemoteView(values,n+1) : null;
                if (view == null && dest is not (byte[] or string)) return null;
                byte[] id=[];
                PdfStructureView? structure=null;
                if (kind=="GoToR" && Get("SD") is object?[] { Length: >= 2 } sd && file.Resolve(sd[0]) is byte[] raw)
                {
                    if (raw.Length>65_536) throw new InvalidDataException("PDF structure ID limit.");
                    id=raw.ToArray();
                    if (file.Version=="2.0" && RemoteView(sd,1) is { } structured)
                        structure=new(structured.Mode,structured.Left,structured.Top,structured.Right,structured.Bottom,structured.Zoom);
                }
                return result with { File = Spec(Get("F")), NewWindow = Get("NewWindow") as bool?, Targets = path,
                    Destination = view, DestinationName = view == null ? Read(dest) : null, LegacyName = dest is string,
                    DestinationKey = Bytes(dest), StructureId = id, StructureView=structure };
            case "ImportData":
                var import = Get("F");
                if (import is Dict { Stream:null } source)
                {
                    import = file.Resolve(source.Get("UF")) ?? file.Resolve(source.Get("F"));
                    if (import == null && !file.Suppresses(Pdf20ReadingPolicy.IgnorePlatformActionTargets))
                        import = file.Resolve(source.Get("DOS")) ?? file.Resolve(source.Get("Mac")) ??
                            file.Resolve(source.Get("Unix"));
                }
                if (import is not byte[] { Length: >0 } importPath || Read(importPath) is not { Length: >0 } targetFile)
                    return null;
                return result with { File = targetFile };
            case "SubmitForm":
                var url = Spec(Get("F"));
                var remote = file.WebAddress(url);
                if (remote == null) return null;
                var names = new List<string>();
                if (Get("Fields") is object?[] fields)
                {
                    fieldList ??= ReadFields();
                    foreach (var field in fields)
                    {
                        if (names.Count >= 65536) throw new InvalidDataException("PDF form action field limit.");
                        if (file.Resolve(field) is byte[] name) names.Add(Read(name));
                        else if (file.Dictionary(field) is { } entry && fieldNames.TryGetValue(entry,out var qualified))
                            names.Add(Read(qualified));
                        else return null;
                    }
                }
                int flags = Get("Flags") == null ? 0 : Index(Get("Flags")) ?? -1;
                if (!PdfFile.SubmitFlags(flags) || Get("Fields") is not (null or object?[]) ||
                    Get("CharSet") is not (null or byte[])) return null;
                return result with { Address = remote.AbsoluteUri, Fields = names, Flags = flags,
                    FieldsSpecified = Get("Fields") != null, CharSet = Get("CharSet") is byte[] charset ? Read(charset) : null };
            case "Sound" or "Movie" or "Rendition" or "GoTo3DView" or "RichMediaExecute":
                var command = kind=="RichMediaExecute" ? file.Dictionary(d.Get("CMD")) : null;
                var operation = kind switch
                {
                    "Movie" => file.Name(d.Get("Operation"),"Play"),
                    "Rendition" => Get("OP") switch
                        { 0d => "Play", 1d => "Stop", 2d => "Pause", 3d => "Resume", 4d => "PlayOrResume", _ => "Script" },
                    "RichMediaExecute" => Read(command?.Get("C")),
                    "GoTo3DView" => "SelectView",
                    _ => "Play"
                };
                int? obj = file.Dictionary(d.Get(kind switch
                {
                    "Movie" => "Annotation", "Sound" => "Sound", "Rendition" => "AN", _ => "TA"
                }))?.Number;
                var args = new List<object?>();
                if (file.Resolve(command?.Get("A")) is { } parameters)
                {
                    foreach (var parameter in parameters as object?[] ?? [parameters])
                    {
                        if (args.Count >= 8192) throw new InvalidDataException("PDF media argument limit.");
                        object? value = file.Resolve(parameter);
                        if (value is not (bool or double or byte[])) return null;
                        args.Add(value is byte[] bytes ? Read(bytes) : value);
                    }
                }
                var v = Get("V");
                var media = new PdfMediaCommand(obj,file.Dictionary(d.Get("TI"))?.Number,operation,
                    Get("T") is byte[] ? Read(Get("T")) : null, v is string or byte[] ? Read(v) : null,
                    Index(v),Math.Clamp(file.Num(d.Get("Volume"),1),-1,1), Get("Synchronous") is true && Get("Repeat")==null,
                    Get("Repeat") is true,Get("Mix") is true,args) { Source = d, DocumentIdentity = file };
                // A rendition script needs its own JavaScript opt-in.
                return result with { Media = media };
            default: return null;
        }
    }
}
