using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfMediaCandidate(int? ObjectNumber, PdfMediaPlan? Plan, string? Reason, string? Alternative);

public sealed partial class PdfDocument
{
    Dict MediaOwner(int index)
    {
        _ = Media;
        if ((uint)index >= mediaOwners.Count) throw new ArgumentOutOfRangeException(nameof(index));
        return mediaOwners[index];
    }

    /// <summary>Evaluate the ordered alternatives without opening a codec. A rejected
    /// selector omits its descendants. Use the first viable candidate whose offsets
    /// can be resolved by the selected player at playback time.</summary>
    public IReadOnlyList<PdfMediaCandidate> MediaCandidates(int index, PdfMediaEnvironment? environment = null,
        CancellationToken token = default) => new MediaChooser(this,index,environment ?? new(),token).Read();

    /// <summary>The caller probes decoder clocks only for otherwise viable choices.
    /// Returning null declines that candidate. An unsupported mandatory offset can
    /// cause selection to continue at the next sibling.</summary>
    public PdfMediaTimeline? SelectMedia(int index, Func<PdfMediaPlan,PdfMediaTiming?> probe,
        PdfMediaEnvironment? environment = null, CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(probe);
        foreach (var item in MediaCandidates(index,environment,token))
        {
            token.ThrowIfCancellationRequested();
            if (item.Plan is not { } plan) continue;
            try
            {
                if (probe(plan) is { } timing) return plan.Resolve(timing);
            }
            catch (NotSupportedException) { }
        }
        return null;
    }

    sealed partial class MediaChooser
    {
        readonly List<PdfMediaCandidate> candidates = [];
        readonly HashSet<Dict> actions = [];
        readonly HashSet<Dict> selectedSounds = [];

        void Add(PdfMediaCandidate value)
        {
            if (candidates.Count >= 65536) throw new InvalidDataException("Media candidate count limit.");
            candidates.Add(value);
        }

        string? Alternative(Dict? clip)
        {
            var path = new HashSet<Dict>();
            while (clip != null && path.Add(clip))
            {
                Charge();
                if (LocalText(Value(clip,"Alt")) is string text) return text;
                if (Name(clip,"S") != "MCS") break;
                clip = file.Dictionary(clip.Get("D"));
            }
            return null;
        }

        void Visit(Dict? root, Dict action)
        {
            // 13.2.3.3. A failed selector suppresses its entire subtree. A
            // reference shared by two branches is evaluated in both places.
            var path = new HashSet<Dict>();
            var pending = new Stack<(Dict? Parent, object?[] Items, int Next)>();
            pending.Push((null,[root],0));
            while (pending.TryPop(out var frame))
            {
                Charge();
                if (frame.Next == frame.Items.Length)
                {
                    if (frame.Parent != null) path.Remove(frame.Parent);
                    continue;
                }
                pending.Push((frame.Parent,frame.Items,frame.Next+1));
                var rendition = file.Dictionary(frame.Items[frame.Next]);
                if (rendition is not { Stream:null } || path.Contains(rendition))
                {
                    Add(new(rendition?.Number,null,"Missing or circular rendition.",null));
                    continue;
                }
                try
                {
                    if (!Criteria(rendition)) throw new Nonviable("Rendition criteria are not met.");
                    switch (Name(rendition,"S"))
                    {
                        case "MR":
                            var plan = Rendition(rendition,action);
                            Add(new(rendition.Number,plan,null,plan.Alternative));
                            break;
                        case "SR":
                            var choices = Items(Value(rendition,"R"));
                            path.Add(rendition);
                            pending.Push((rendition,choices,0));
                            break;
                        default: throw new Nonviable("Unknown rendition subtype.");
                    }
                }
                catch (Nonviable ex)
                {
                    Add(new(rendition.Number,null,ex.Message,Alternative(file.Dictionary(rendition.Get("C")))));
                }
            }
        }

        void Action(object? raw)
        {
            foreach (var action in ActionSequence(file,raw,actions,()=>Charge()))
            {
                if (media.Type == "SoundAction" && Name(action,"S") == "Sound" &&
                    file.Dictionary(action.Get("Sound")) is { Stream:not null } stream && selectedSounds.Add(stream))
                {
                    if (Asset(stream) is int asset) Sound(asset, action);
                }
                else if (media.Type == "Screen" && Name(action,"S") == "Rendition" &&
                    (file.Dictionary(action.Get("AN")) is not { } target || target == owner) &&
                    Value(action,"OP") is null or 0d or 4d && file.Dictionary(action.Get("R")) is { } rendition)
                    Visit(rendition,action);
            }
        }

        void Sound(int asset, Dict? action)
        {
            double volume = file.Num(action?.Get("Volume"),1);
            if (volume is < -1 or > 1 || !double.IsFinite(volume)) throw new Nonviable("Invalid sound volume.");
            bool repeat = Value(action,"Repeat") is true;
            var plan = new PdfMediaPlan(index,asset,media.Title,"audio/wav",env.Viewer.Name)
            {
                Identity = owner, ActionObject = action?.Number, Root = action, Volume = Math.Max(0,volume),
                Repeats = repeat ? 0 : 1, Mode = repeat ? "Repeat" : "Once", Mix = Value(action,"Mix") is true,
                Synchronous = Value(action,"Repeat") == null && Value(action,"Synchronous") is true,
                Window = new() { Kind = 2 }
            };
            Add(new(action?.Number ?? owner.Number,plan,null,null));
        }

        PdfMovieTime? MovieTime(object? entry)
        {
            if (entry == null) return null;
            return file.TryMovieTime(entry,out var time) ? time : throw new Nonviable("Invalid movie time.");
        }

        void Movie()
        {
            var movie = Dictionary(owner,"Movie") ?? throw new Nonviable("Missing movie data.");
            var entry = Value(owner,"A");
            if (entry is not (null or bool or Dict { Stream:null })) throw new Nonviable("Invalid movie activation.");
            var activation = entry as Dict;
            if (Asset(file.Resolve(movie.Get("F"))) is not int asset) throw new Nonviable("Unavailable external movie.");
            if (Value(activation,"Mode") is not (null or string) ||
                Value(activation,"Synchronous") is not (null or bool) ||
                Value(activation,"ShowControls") is not (null or bool) ||
                Value(activation,"Volume") is not (null or double) ||
                Value(activation,"Rate") is not (null or double))
                throw new Nonviable("Invalid movie activation options.");
            string mode = Value(activation,"Mode") as string ?? "Once";
            if (mode is not ("Once" or "Open" or "Repeat" or "Palindrome")) throw new Nonviable("Unknown movie mode.");
            double rotation = file.Num(movie.Get("Rotate")), volume = file.Num(activation?.Get("Volume"),1);
            if (Value(movie,"Rotate") is { } angle && !file.IsInteger(angle) || rotation % 90 != 0 ||
                volume is < -1 or > 1 || Value(movie,"Aspect") is { } size && !file.MovieSize(size,false,out _,out _))
                throw new Nonviable("Invalid movie dimensions, rotation or volume.");
            var window = new PdfMediaWindow();
            if (Value(activation,"FWScale") is { } scale)
            {
                if (scale is not object?[] ratio || ratio.Length != 2 || !Integer(file.Resolve(ratio[0]),1) ||
                    !Integer(file.Resolve(ratio[1]),1) || !file.MovieSize(Value(movie,"Aspect"),true,out var w,out var h))
                    throw new Nonviable("Invalid movie floating window.");
                double zoom = file.Num(ratio[0])/file.Num(ratio[1]);
                if (!(w*zoom is > 0 and <= int.MaxValue) || !(h*zoom is > 0 and <= int.MaxValue))
                    throw new Nonviable("Invalid movie dimensions.");
                window = new() { Kind = 0, MonitorIndex = env.SelectMonitor(0), RelativeTo = 3,
                    Width = Math.Max(1,(int)Math.Round(w*zoom)), Height = Math.Max(1,(int)Math.Round(h*zoom)) };
                double x = .5, y = .5;
                if (Value(activation,"FWPosition") is { } position)
                {
                    if (position is not object?[] { Length:2 } pair || file.Resolve(pair[0]) is not double left ||
                        file.Resolve(pair[1]) is not double top || left is < 0 or > 1 || top is < 0 or > 1)
                        throw new Nonviable("Invalid movie window location.");
                    (x,y) = (left,top);
                }
                window = window with { Bounds = env.Place(window,x,y) };
            }
            var plan = new PdfMediaPlan(index,asset,media.Title,media.Assets[asset].Format,env.Viewer.Name)
            {
                Identity = owner, Root = movie, Volume = Math.Max(0,volume),
                Start = MovieTime(Value(activation,"Start")), Duration = MovieTime(Value(activation,"Duration")),
                Rate = file.Num(activation?.Get("Rate"),1), Synchronous = Value(activation,"Synchronous") is true,
                UserControls = Value(activation,"ShowControls") is true, Rotation = (int)(rotation % 360 + 360) % 360,
                Window = window, Mode = mode, Repeats = mode is "Repeat" or "Palindrome" ? 0 : 1
            };
            Add(new(owner.Number,plan,null,null));
        }

        void Rich(PdfRichMedia rich, int configuration)
        {
            var config = rich.Configurations[configuration];
            var layout = rich.PresentationFor(configuration);
            int i = -1;
            foreach (var instance in config.Instances)
            {
                Charge();
                i++;
                if (instance.Subtype is not ("3D" or "Video" or "Sound") || instance.AssetIndex is not int id)
                {
                    Add(new(instance.ObjectNumber,null,"Unavailable or unsupported RichMedia instance.",null));
                    continue;
                }
                var item = media.Assets[id];
                var plan = new PdfMediaPlan(index,id,config.Name,item.Format,env.Viewer.Name)
                {
                    Identity = owner, Root = instance.Source, Configuration = configuration, Instance = i,
                    UserControls = layout.Toolbar, Window = new PdfMediaWindow
                    {
                        Kind = rich.Presentation.Style == "Windowed" ? 0 : 3,
                        Width = (int)Math.Min(int.MaxValue,rich.Presentation.Window.Width.Default),
                        Height = (int)Math.Min(int.MaxValue,rich.Presentation.Window.Height.Default),
                        Opacity = rich.Presentation.Transparent ? 0 : 1
                    }
                };
                Add(new(instance.ObjectNumber,plan,null,null));
            }
        }

        internal IReadOnlyList<PdfMediaCandidate> Read()
        {
            token.ThrowIfCancellationRequested();
            try
            {
                switch (media.Type)
                {
                    case "SoundAction" when media.AnnotationIndex<0:
                        if (Asset(file.Dictionary(owner.Get("Sound"))) is int id) Sound(id,owner);
                        else throw new Nonviable("Unavailable external sound.");
                        break;
                    case "Screen" or "SoundAction":
                        Action(owner.Get("A"));
                        if (file.Dictionary(owner.Get("AA")) is { } aa)
                            foreach (var additional in aa.Values) Action(additional);
                        if (media.Type == "Screen")
                            foreach (var action in document.ScreenActions(owner)) Action(action);
                        break;
                    case "Sound":
                        if (media.Assets.Count > 0) Sound(0,null);
                        else throw new Nonviable("Unavailable external sound.");
                        break;
                    case "Movie": Movie(); break;
                    case "RichMedia":
                        var rich = document.RichMedia(index);
                        if (rich.InitialConfiguration is int first)
                        {
                            Rich(rich,first);
                            for (int i = 0; i < rich.Configurations.Count; i++)
                                if (i != first) Rich(rich,i);
                        }
                        else throw new Nonviable("Missing RichMedia configuration.");
                        break;
                    default:
                        for (int i = 0; i < media.Assets.Count; i++)
                            Add(new(owner.Number,new(index,i,media.Title,media.Assets[i].Format,env.Viewer.Name)
                                { Identity = owner },null,null));
                        break;
                }
            }
            catch (Nonviable ex) { Add(new(owner.Number,null,ex.Message,null)); }
            return candidates.AsReadOnly();
        }
    }
}
