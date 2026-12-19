using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed record PdfMediaAnimation(string Style, int PlayCount, double Speed)
{
    /// <summary>13.6.3 and 13.7.2.2.4. One oscillation covers the outward
    /// and return phases. The phase multiplier acts on radians per second.</summary>
    public double TimeAt(double elapsed, double first, double last)
    {
        if (!double.IsFinite(elapsed) || elapsed < 0 || !double.IsFinite(first) ||
            !double.IsFinite(last) || !double.IsFinite(last-first) || last < first)
            throw new ArgumentOutOfRangeException(nameof(elapsed));
        if (Style is not ("Linear" or "Oscillating") || PlayCount == 0 || first == last) return first;
        if (!(Speed > 0) || !double.IsFinite(Speed * elapsed)) throw new InvalidDataException("Animation scale.");
        double span = last - first, phase = Speed * elapsed;
        if (Style == "Oscillating")
            return PlayCount > 0 && phase >= 2 * Math.PI * PlayCount ? first :
                first + span * .5 * (1 - Math.Cos(phase));
        return PlayCount > 0 && phase >= span * PlayCount ? last : first + phase % span;
    }
}

public sealed record PdfRichDimension(double Default, double Min, double Max);
public sealed record PdfRichWindow(PdfRichDimension Width, PdfRichDimension Height, string Horizontal,
    string Vertical, double XOffset, double YOffset, bool RightToLeft)
{
    /// <summary>Use unscaled default user units. The page zoom and rotation
    /// do not affect a floating window.</summary>
    public PdfViewBox Place(PdfViewBox area, double? requestedWidth = null, double? requestedHeight = null)
    {
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        static (double Offset, double Length) Axis(double size, PdfRichDimension dimension,
            double? requested, string align, double delta, bool flip)
        {
            double length = Math.Min(size, Math.Clamp(requested ?? dimension.Default,dimension.Min,dimension.Max));
            if (!double.IsFinite(length) || !double.IsFinite(delta)) throw new ArgumentException("Media window dimensions.");
            double span = size - length;
            double offset = align switch { "Center" => span/2 + delta, "Far" => span - delta, _ => delta };
            return (Math.Clamp(flip ? span - offset : offset, 0, span),length);
        }
        var (x,w) = Axis(area.Width,Width,requestedWidth,Horizontal,XOffset,RightToLeft);
        var (y,h) = Axis(area.Height,Height,requestedHeight,Vertical,YOffset,false);
        return new(area.Left+x,area.Top+y,w,h);
    }
}

public sealed record PdfRichPresentation(string Style, bool Transparent, bool NavigationPane,
    bool Toolbar, bool PassContextClick, PdfRichWindow Window);
public sealed record PdfRichInstance(int? ObjectNumber, string Subtype, int? AssetIndex, string? Name)
{
    internal Dict? Source { get; init; }
}
public sealed record PdfRichConfiguration(int? ObjectNumber, string Name, string Subtype,
    IReadOnlyList<PdfRichInstance> Instances);
public sealed record PdfRichView(int? ObjectNumber, string Name, string InternalName,
    bool HasSnapshot, IReadOnlyList<int?> ParameterInstances)
{
    internal Dict? Source { get; init; }
}
public sealed record PdfRichMedia(string Activation, string Deactivation, int? InitialConfiguration,
    int? InitialView, PdfMediaAnimation Animation, PdfRichPresentation Presentation,
    IReadOnlyList<PdfRichConfiguration> Configurations, IReadOnlyList<PdfRichView> Views,
    IReadOnlyList<int?> ScriptAssets)
{
    internal bool? ToolbarSetting { get; init; }

    /// <summary>The toolbar setting applies to the primary 3D configuration.
    /// Audio and video players retain their own playback controls.</summary>
    public PdfRichPresentation PresentationFor(int configuration) => Presentation with
    {
        Toolbar=Configurations[configuration].Subtype=="3D" && (ToolbarSetting??true)
    };
}
public sealed record PdfRichState(int Instance, string? Text, byte[]? Bytes)
{
    /// <summary>For node state, the model's identifier. Null indicates
    /// configuration instance state supplied by the view Params array.</summary>
    public string? Node { get; init; }
}
public sealed record PdfRichBookmark(int Configuration, int? View, IReadOnlyList<PdfRichState> State);

public sealed partial class PdfDocument
{
    readonly Dictionary<int,PdfRichMedia> richMedia = [];
    readonly HashSet<PdfRichMediaSession> richSessions = [];

    PdfRichWindow MediaGeometry(Dict? geometry)
    {
        var placement = file.Dictionary(geometry?.Get("Position"));
        PdfRichDimension Axis(string key, int fallback)
        {
            var d = file.Dictionary(geometry?.Get(key));
            double min = file.Num(d?.Get("Min"),72), max = file.Num(d?.Get("Max"),fallback*2),
                value = file.Num(d?.Get("Default"),fallback);
            return min > 0 && max >= min && double.IsFinite(max+value)
                ? new(Math.Clamp(value,min,max),min,max) : new(fallback,72,fallback*2);
        }

        string Alignment(string key, string fallback) => file.Name(placement?.Get(key)) is "Near" or "Center" or "Far"
            ? file.Name(placement?.Get(key)) : fallback;
        bool rtl;
        try
        {
            var language = CatalogLanguage;
            rtl = language.Length is > 0 and <= 128 && new System.Globalization.CultureInfo(language).TextInfo.IsRightToLeft;
        }
        catch (ArgumentException) { rtl = false; }
        return new PdfRichWindow(Axis("Width",288),Axis("Height",216),
            Alignment("HAlign","Far"),Alignment("VAlign","Near"),file.Num(placement?.Get("HOffset"),18),
            file.Num(placement?.Get("VOffset"),18),rtl);
    }

    static PdfMediaAnimation AnimationStyle(PdfFile file, Dict? style, bool rich)
    {
        string type = file.Name(style?.Get("Subtype"));
        if (type is not ("Linear" or "Oscillating")) return new("None",0,1);
        double count = file.Num(style?.Get(rich ? "PlayCount" : "PC"),rich ? -1 : 0);
        double scale = file.Num(style?.Get(rich ? "Speed" : "TM"),1);
        return new(type,count >= int.MinValue && count <= int.MaxValue && count == (int)count ? (int)count : 0,
            scale > 0 && double.IsFinite(scale) ? scale : 1);
    }

    /// <summary>Read activation choices, assets and presentation defaults only.
    /// No state streams, scripts or actual media data are decoded.</summary>
    public PdfRichMedia RichMedia(int index)
    {
        var annotation = MediaOwner(index);
        if (Media[index].Type != "RichMedia") throw new ArgumentException("Expected a RichMedia annotation.");
        if (richMedia.TryGetValue(index,out var stored)) return stored;
        var settings = file.Dictionary(annotation.Get("RichMediaSettings"));
        var content = file.Dictionary(annotation.Get("RichMediaContent")) ??
            throw new InvalidDataException("Missing rich media content.");
        var activation = file.Dictionary(settings?.Get("Activation"));
        var deactivation = file.Dictionary(settings?.Get("Deactivation"));
        var presentation = file.Dictionary(activation?.Get("Presentation"));
        int work = 250000;
        long left = 16 * 1024 * 1024;
        void Charge()
        {
            if (--work < 0) throw new InvalidDataException("RichMedia entry limit.");
        }
        string Text(object? raw)
        {
            var label = file.Text(raw);
            if ((left -= label.Length) < 0) throw new InvalidDataException("RichMedia label limit.");
            return label;
        }
        var window = MediaGeometry(file.Dictionary(presentation?.Get("Window")));
        var names = new Dictionary<Dict,string>();
        foreach (var (name,spec) in Pairs(content.Get("Assets"),"Names"))
        {
            Charge();
            if (spec is Dict d) names.TryAdd(d, Text(name));
        }
        var byStream = new Dictionary<Dict,int>();
        var streams = mediaStreams[index];
        for (int i = 0; i < streams.Count; i++) byStream.TryAdd(streams[i],i);
        // EC3 issue 58. An instance may use an independent file specification.
        // Script references below still require membership in the asset tree.
        int? Asset(Dict? spec) => spec != null && LocalMediaFile(spec) is { } stream &&
            byStream.TryGetValue(stream,out int id) ? id : null;
        var configs = new List<PdfRichConfiguration>();
        var views = new List<PdfRichView>();
        int? initial = null, viewIndex = null;
        var preferred = file.Dictionary(activation?.Get("Configuration"));
        foreach (var raw in file.Array(content.Get("Configurations")))
        {
            Charge();
            if (file.Dictionary(raw) is not { Stream:null } config) continue;
            if (config == preferred) initial = configs.Count;
            var instances = new List<PdfRichInstance>();
            foreach (var entry in file.Array(config.Get("Instances")))
            {
                Charge();
                if (file.Dictionary(entry) is not { Stream:null } instance) continue;
                var spec = instance.Get("Asset") is Reference reference ? file.Dictionary(reference) : null;
                string subtype = file.Name(instance.Get("Subtype"));
                var name = spec == null ? null : names.GetValueOrDefault(spec) ?? Text(spec.Get("UF") ?? spec.Get("F"));
                instances.Add(new(instance.Number,subtype,Asset(spec),name) { Source = instance });
            }
            configs.Add(new(config.Number,Text(config.Get("Name")),file.Name(config.Get("Subtype"),
                instances.FirstOrDefault()?.Subtype ?? ""),instances.AsReadOnly()));
        }
        var view = file.Dictionary(activation?.Get("View"));
        foreach (var raw in file.Array(content.Get("Views")))
        {
            Charge();
            if (file.Dictionary(raw) is not { Stream:null } item) continue;
            if (view == item) viewIndex = views.Count;
            var references = new List<int?>();
            foreach (var parameter in file.Array(item.Get("Params")))
            {
                Charge();
                references.Add(file.Dictionary(file.Dictionary(parameter)?.Get("Instance"))?.Number);
            }
            views.Add(new(item.Number, Text(item.Get("XN")),Text(item.Get("IN")),
                file.Dictionary(item.Get("Snapshot")) is { Stream:not null },references.AsReadOnly()) { Source = item });
        }
        var scripts = new List<int?>();
        foreach (var script in file.Array(activation?.Get("Scripts")))
        {
            Charge();
            scripts.Add(script is Reference && file.Dictionary(script) is { } spec && names.ContainsKey(spec)
                ? Asset(spec) : null);
        }
        if (configs.Count > 0) initial ??= 0;
        if (views.Count > 0) viewIndex ??= 0;
        bool model = initial is int id && configs[id].Subtype == "3D";
        var layout = new PdfRichPresentation(file.Name(presentation?.Get("Style")) == "Windowed" ? "Windowed" : "Embedded",
            file.Resolve(presentation?.Get("Transparent")) is true, file.Resolve(presentation?.Get("NavigationPane")) is true,
            file.Resolve(presentation?.Get("Toolbar")) as bool? ?? model,
            file.Resolve(presentation?.Get("PassContextClick")) is true,window);
        return richMedia[index] = new(file.Name(activation?.Get("Condition"),"XA"),
            file.Name(deactivation?.Get("Condition"),"XD"),initial,viewIndex,
            AnimationStyle(file,file.Dictionary(activation?.Get("Animation")),true),layout,
            configs.AsReadOnly(),views.AsReadOnly(),scripts.AsReadOnly())
            { ToolbarSetting=file.Resolve(presentation?.Get("Toolbar")) as bool? };
    }

    /// <summary>Render the stored view snapshot in place of current media.</summary>
    public PageScene? RichSnapshot(int mediaIndex, int viewIndex)
    {
        CheckExtraction();
        var view = RichMedia(mediaIndex).Views[viewIndex];
        if (file.Dictionary(view.Source?.Get("Snapshot")) is not { Stream:not null } snapshot) return null;
        file.CheckAssetGrant(snapshot);
        return MediaArtwork(snapshot,Media[mediaIndex].Page);
    }

    internal IReadOnlyList<PdfRichState> RichViewState(int mediaIndex, int configuration, int? selected)
    {
        CheckExtraction();
        if (selected == null) return [];
        var media = RichMedia(mediaIndex);
        var view = media.Views[selected.Value];
        var instances = media.Configurations[configuration].Instances;
        var ids = new Dictionary<Dict,int>();
        for (int i = 0; i < instances.Count; i++)
            if (instances[i].Source is { } source) ids.TryAdd(source,i);
        var state = new List<PdfRichState>();
        long left = 16 * 1024 * 1024;
        void Add(Dict entry,int id,string? node)
        {
            var raw=file.Resolve(entry.Get("Data"));
            if (raw is byte[] data)
            {
                if ((left-=data.Length)<0) throw new InvalidDataException("RichMedia view state limit.");
                state.Add(new(id,file.Text(data),null) { Node=node });
            }
            else if (raw is Dict { Stream:not null } d && d.Get("F")==null)
            {
                file.CheckAssetGrant(d);
                var bytes=DecodeMedia(d);
                if ((left-=bytes.Length)<0) throw new InvalidDataException("RichMedia view state limit.");
                state.Add(new(id,null,bytes.ToArray()) { Node=node });
            }
            else throw new InvalidDataException("Invalid RichMedia view data.");
        }
        int work=250000;
        foreach (var value in file.Array(view.Source?.Get("Params")))
        {
            if (--work<0) throw new InvalidDataException("RichMedia view state limit.");
            var entry=file.Dictionary(value);
            if (file.Dictionary(entry?.Get("Instance")) is { } target && ids.TryGetValue(target,out int id))
                Add(entry!,id,null);
        }
        // 13.6.4.7. Resolve nested node arrays in depth-first order. Only
        // the last entry for a node and instance contributes data. Earlier
        // state streams, including inactive instances, remain untouched.
        var nodes=new Dictionary<(int Instance,string Name),Dict>();
        var path=new HashSet<object?[]>();
        void Walk(object?[] items,int depth)
        {
            if (depth>64 || !path.Add(items)) throw new InvalidDataException("Cyclic RichMedia node array.");
            foreach (var value in items)
            {
                if (--work<0) throw new InvalidDataException("RichMedia view state limit.");
                var obj=file.Resolve(value);
                if (obj is object?[] nested) Walk(nested,depth+1);
                else if (obj is Dict entry && file.Dictionary(entry.Get("Instance")) is { } target &&
                    ids.TryGetValue(target,out int id) && file.Resolve(entry.Get("N")) is byte[] key)
                {
                    if ((left-=key.Length)<0) throw new InvalidDataException("RichMedia view state limit.");
                    nodes[(id,file.Text(key))]=entry;
                }
            }
            path.Remove(items);
        }
        Walk(file.Array(view.Source?.Get("NA")),0);
        foreach (var (key,entry) in nodes)
            if (file.Resolve(entry.Get("Data"))!=null) Add(entry,key.Instance,key.Name);
        return state.AsReadOnly();
    }

    /// <summary>Create an inactive session. Only an explicit call to Activate,
    /// or an opted-in page notification, can activate its artwork.</summary>
    public PdfRichMediaSession OpenRichMedia(int index, bool allowPageActivation = false,
        IPdfRichMediaRuntime? runtime = null)
    {
        CheckExtraction();
        if (richSessions.Count >= 1024) throw new InvalidOperationException("RichMedia session count limit.");
        var session = new PdfRichMediaSession(this,index,RichMedia(index),allowPageActivation,runtime);
        richSessions.Add(session);
        return session;
    }

    internal void ForgetRich(PdfRichMediaSession session) => richSessions.Remove(session);
}
