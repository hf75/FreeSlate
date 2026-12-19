using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

// Deterministic host with no audio, video, script, network or device output.
sealed class MediaExercise(PdfDocument document, MediaExercise.Settings settings) : IPdfActionHost
{
    internal sealed record Settings
    {
        public PdfMediaEnvironment Environment { get; init; } = new();
        public PdfMediaTiming Timing { get; init; } = new(10);
        public Dictionary<int,PdfMediaTiming> Sources { get; init; } = [];
        public bool Embedded { get; init; }
        public int[] Reject { get; init; } = [];
        public double[]? Geometry { get; init; }
        public PdfViewBox? Resize { get; init; }
        public string[]? References { get; init; }
        public string? MediaBase { get; init; }
        public PdfExternalStream[] External { get; init; } = [];
        public Dictionary<int,byte[]>? Supplied { get; init; }
        public string? SupplyMode { get; init; }
        public bool PosterProbe { get; init; }
        public string? PosterDecoder { get; init; }
        public SlideExercise.Settings? Slide { get; init; }
        public int[]? AudioTarget { get; init; }
    }

    PdfMediaSession? current;
    readonly List<PdfMediaSession> sessions = [];
    readonly List<int?> probed = [];
    PdfMediaPayload? payload;
    readonly List<string> operations = [];
    readonly List<object> history = [];
    PdfMediaTiming? Probe(PdfMediaPlan plan)
    {
        probed.Add(plan.AssetIndex);
        if (settings.Embedded)
        {
            payload=document.ReadPlaybackSource(plan);
            return payload.Timing;
        }
        if (plan.AssetIndex is not int id) return settings.Timing;
        return settings.Reject.Contains(id) ? null : settings.Sources.GetValueOrDefault(id,settings.Timing);
    }
    public bool Allow(PdfActionNotice action) => action.Type is "Sound" or "Movie" or "Rendition";
    public bool Handle(PdfActionRequest request)
    {
        operations.Add(request.Media?.Operation ?? "");
        bool handled = document.ApplyMediaCommand(request,Probe,out var selected,settings.Environment);
        if (handled)
        {
            current = selected;
            if (selected != null && !sessions.Contains(selected)) sessions.Add(selected);
        }
        return handled;
    }

    void Record(string input, object? outcome)
    {
        history.Add(new
        {
            input, outcome, which = current == null ? -1 : sessions.IndexOf(current),
            items = sessions.Select(s => new { s.State, s.Position, s.Volume, s.Audible,
                s.RetainsControl, s.ControllerVisible, s.Timeline.Plan.MediaIndex }).ToArray()
        });
    }

    void Step(string input)
    {
        static double Num(string v) => double.Parse(v,System.Globalization.CultureInfo.InvariantCulture);
        object? outcome = null;
        switch (input.Split(':'))
        {
            case ["act","doc",var key]: outcome=document.DispatchDocumentAction(key,this); break;
            case ["act",var page,var index,var trigger]:
                outcome = document.DispatchAction(int.Parse(page),index == "-" ? null : int.Parse(index),trigger,this);
                break;
            case ["activate"]: current!.Activate(); break;
            case ["wait", var amount]: foreach (var s in sessions) s.Elapse(Num(amount)); break;
            case ["seek", var position]: current!.Seek(Num(position)); break;
            case ["volume", var volume]: current!.SetVolume(Num(volume)); break;
            case ["pause"]: current!.Pause(); break;
            case ["play"]: current!.Play(); break;
            case ["stop"]: current!.Stop(); break;
            case ["close"]: document.Dispose(); break;
            default: throw new ArgumentException("Unknown media control.");
        }
        Record(input,outcome);
    }

    public static int Run(string[] args, Func<string,PdfDocument> open)
    {
        try
        {
            int index = int.Parse(args[2]);
            var settings = args[3] == "-" ? new Settings() : JsonSerializer.Deserialize<Settings>(File.ReadAllBytes(args[3]))!;
            using var supplied = settings.External.Length == 0 ? null : File.OpenRead(args[1]);
            using var doc = supplied == null ? open(args[1]) : PdfDocument.OpenWithExternalStreams(supplied,settings.External);
            if (settings.Slide is { } show) return new SlideExercise(show).Run(doc,index);
            var suppliedItems=new List<object>();
            IReadOnlyList<PdfMediaReference> pending=[];
            if (settings.Supplied!=null)
            {
                pending=doc.PendingMedia(index);
                foreach (var (slot,source) in settings.Supplied)
                {
                    var request=pending.Single(r=>r.ReferenceIndex==slot);
                    if (settings.SupplyMode=="foreign")
                    {
                        using var other=open(args[1]);
                        request=other.PendingMedia(index).Single(r=>r.ReferenceIndex==slot);
                    }
                    if (settings.SupplyMode=="copy") request=request with { };
                    var data=settings.SupplyMode=="large" ? new byte[128*1024*1024+1] : source;
                    int asset=doc.SupplyMedia(request,data);
                    if (settings.SupplyMode=="repeat") doc.SupplyMedia(request,data);
                    Array.Clear(data);
                    var bytes=doc.ReadMediaAsset(index,asset);
                    suppliedItems.Add(new { asset, length=bytes.Length, head=bytes.Take(8).ToArray(),
                        supplied=doc.Media[index].Assets[asset].Supplied });
                }
            }
            int[]? posterPixel=null,afterPoster=null;
            var posterCalls=new List<object>();
            if (settings.PosterProbe)
            {
                static int[] Pixel(FreeSlate.Rendering.PageScene scene)
                {
                    if (scene.Width*scene.Height>10_000_000) throw new InvalidDataException("Movie test image limit.");
                    using var image=SkiaSharp.SKBitmap.Decode(FreeSlate.Skia.SkiaScene.Png(scene,.75));
                    var pixel=image.GetPixel(image.Width/2,image.Height/2);
                    return [pixel.Red,pixel.Green,pixel.Blue];
                }
                int page=doc.Media[index].Page;
                if (settings.PosterDecoder==null) posterPixel=Pixel(doc.DisplayPage(page).Scene);
                else
                {
                    var scoped=doc.ReadMoviePosterPage(index,r=>
                    {
                        posterCalls.Add(new { r.Codec,r.Track,r.Sample,r.Time,r.Width,r.Height,r.Movie.ContentType });
                        return settings.PosterDecoder switch
                        {
                            "none"=>null,
                            "bad"=>new(2,2,new byte[1]),
                            "large"=>new(int.MaxValue,int.MaxValue,new byte[1]),
                            _=>new(1,1,new byte[] { 70,120,190,255 })
                        };
                    });
                    posterPixel=Pixel(scoped.Scene);
                    afterPoster=Pixel(doc.DisplayPage(page).Scene);
                }
            }
            var lifetime = doc.MediaLifetime;
            var host = new MediaExercise(doc,settings);
            var alternatives = doc.MediaCandidates(index,settings.Environment);
            var timeline = doc.SelectMedia(index,host.Probe,settings.Environment);
            var geometry = settings.Geometry is [var w,var h,var pw,var ph] && timeline != null
                ? PdfMediaWindow.Fit(timeline.Plan.Fit,w,h,pw,ph) : (PdfViewBox?)null;
            var fit = Enumerable.Range(0,7).Select(i => settings.Environment.SelectMonitor(i)).ToArray();
            if (timeline != null && args.Length > 4 && !args[4].StartsWith("act:",StringComparison.Ordinal))
            {
                var plan = timeline.Plan;
                host.current = doc.OpenMedia(plan,host.payload?.Timing ?? (plan.AssetIndex is int id
                    ? settings.Sources.GetValueOrDefault(id,settings.Timing) : settings.Timing));
                host.sessions.Add(host.current);
            }
            foreach (string step in args.Skip(4)) host.Step(step);
            PdfPcmAudio? audio = settings.AudioTarget is [var sampleRate,var channels] &&
                timeline?.Plan.AssetIndex is int selected
                ? doc.ReadAudio(index,selected).ForPlayback(sampleRate,channels) : null;
            var options = new JsonSerializerOptions { MaxDepth = 256 };
            options.Converters.Add(new JsonStringEnumConverter());
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                timing=host.payload?.Timing, format=host.payload?.ContentType, bytes=host.payload?.Bytes.Length,
                resized = settings.Resize is { } requested && timeline?.Plan.Window.Kind == 0
                    ? timeline.Plan.Window.ConstrainResize(requested) : (PdfViewBox?)null,
                audio = audio == null ? null : new
                {
                    audio.Rate, audio.Channels, audio.Frames,
                    samples=audio.Samples.Span[..Math.Min(audio.Samples.Length,128)].ToArray()
                },
                pending,suppliedItems,posterPixel,posterCalls,afterPoster,
                remaining=settings.Supplied==null ? null : doc.PendingMedia(index),
                available=settings.Supplied==null ? null : doc.Media.Select(m=>m.Assets.Count).ToArray(),
                mediaClosed = lifetime.IsCancellationRequested,
                alternatives, timeline, geometry, monitors = fit, host.probed, host.operations, host.history,
                addresses=settings.References?.Select(link=>timeline?.Plan.ResolveMediaReference(link,settings.MediaBase))
            }, options));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
    }
}
