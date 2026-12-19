using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class MediaChooser
    {
        static double Span(PdfFile file, object? raw)
        {
            if (raw is Dict { Stream:null } d && file.Name(d.Get("S")) == "S" &&
                file.Resolve(d.Get("V")) is double n && double.IsFinite(n) && n >= 0) return n;
            throw new Nonviable("Invalid media timespan.");
        }

        PdfMediaOffset? Offset(Options section, string key, bool mandatory)
        {
            var raw = section.Get(key);
            if (raw == null) return null;
            try
            {
                if (raw is Dict { Stream:null } d)
                    switch (Name(d,"S"))
                    {
                        case "T": return new("T", Span(file,Value(d,"T")), null, mandatory);
                        case "F" when Value(d,"F") is { } frame && Integer(frame): return new("F",(double)frame,null,mandatory);
                        case "M" when Value(d,"M") is byte[] data: return new("M",0,Text(data),mandatory);
                    }
                throw new Nonviable("Unrecognised section offset.");
            }
            catch (Nonviable) when (!mandatory) { return null; }
        }

        (string Name, bool Allowed) Temporary(Dict? clip)
        {
            if (Dictionary(clip,"P") is not { } permission) return ("TEMPNEVER", false);
            if (Value(permission,"Type") is not (null or "MediaPermissions") ||
                permission.Keys.Any(k => k is not ("Type" or "TF") && Value(permission,k) != null))
                throw new Nonviable("Unknown media permission.");
            var value = Value(permission,"TF");
            if (value != null && (value is not byte[] data || data.Any(b=>b>127)))
                throw new Nonviable("Invalid temporary file permission.");
            // Table 275 / 286. An unknown TF spelling never permits a file,
            // but still allows an in-memory player to try the clip.
            string policy = value == null ? "TEMPNEVER" : Text(value);
            if (policy is not ("TEMPALWAYS" or "TEMPEXTRACT" or "TEMPACCESS")) policy = "TEMPNEVER";
            var rights = document.AccessRights;
            return (policy, policy switch
            {
                "TEMPNEVER" => false, "TEMPALWAYS" => true,
                "TEMPEXTRACT" => rights.CanCopy, "TEMPACCESS" => rights.CanCopy || rights.CanExtractForAccessibility,
                _ => false
            });
        }

        PdfMediaWindow Window(Dict? screen)
        {
            var options = Options.Read(this,screen,"W","B","O","M","F");
            int kind = options.Number("W",3,3);
            if (!env.Windows.Contains(kind))
            {
                if (options.Must("W") || !env.Windows.Contains(3))
                    throw new Nonviable("Unsupported media window.");
                kind = 3;
            }
            double opacity = kind is 1 or 2 ? 1 : options.Choice("O",1d,v => v is double n and >= 0 and <= 1
                ? n : throw new Nonviable("Invalid media opacity."));
            double[] background = kind == 2 || opacity == 0 ? [0,0,0] : options.Choice<double[]>("B",[0,0,0], value =>
                value is object?[] {Length:3} values && values.All(v => file.Resolve(v) is double and >= 0 and <= 1)
                    ? values.Select(v => file.Num(v)).ToArray() : throw new Nonviable("Invalid background."));
            int? monitor = kind is 0 or 1 ? env.SelectMonitor(options.Number("M",0,6)) : null;
            var window = new PdfMediaWindow { Kind = kind, Background = background, Opacity = opacity, MonitorIndex = monitor };
            if (kind == 0)
            {
                var f = options.Nested("F","Type","D","RT","P","O","T","UC","R","TT");
                if (f.Get("D") is not object?[] dimensions || dimensions.Length != 2 ||
                    !Integer(file.Resolve(dimensions[0])) || !Integer(file.Resolve(dimensions[1])))
                    throw new Nonviable("Missing floating media dimensions.");
                bool title = f.Flag("T",true);
                window = window with
                {
                    Frame = env.FloatingFrame,
                    Width = (int)file.Num(dimensions[0]), Height = (int)file.Num(dimensions[1]),
                    RelativeTo = f.Number("RT",0,3), Position = f.Number("P",4,8), Offscreen = f.Number("O",1,2),
                    TitleBar = title, UserClose = title && f.Flag("UC",true), Resize = f.Number("R",0,2),
                    Title = title ? LocalText(f.Get("TT")) : null
                };
            }
            try { return window with { Bounds = env.Place(window) }; }
            catch (NotSupportedException) { throw new Nonviable("Floating window outside available monitors."); }
        }

        Dictionary<Dict,int>? assetNumbers;

        int? Asset(object? entry)
        {
            if (entry==null) return null;
            var spec=file.SuppliedMedia.GetValueOrDefault((media.Page,media.AnnotationIndex,entry)) ?? entry as Dict;
            if (spec == null) return null;
            if (assetNumbers == null)
            {
                var entries = document.mediaStreams[index];
                Charge(entries.Count);
                assetNumbers = [];
                for (int i = 0; i < entries.Count; i++) assetNumbers.TryAdd(entries[i],i);
            }
            if (spec.Stream != null) return assetNumbers.TryGetValue(spec,out int form) ? form : null;
            var embedded = file.Dictionary(spec.Get("EF"));
            foreach (string key in file.FileKeys(media: true))
            {
                Charge();
                if (file.Dictionary(embedded?.Get(key)) is not { } item) continue;
                if (assetNumbers.TryGetValue(item, out int id)) return id;
            }
            return null;
        }

        PdfMediaPlan Rendition(Dict rendition, Dict action)
        {
            var play = Dictionary(rendition,"P");
            var options = Options.Read(this,play,"V","C","F","D","A","RC");
            int volume = options.Number("V",100);
            var duration = options.Choice<(string Kind, double? Time)>("D",("I",null),raw =>
            {
                if (raw is Dict { Stream:null } d)
                {
                    if (Name(d,"S") is "I" or "F") return (Name(d,"S"),null);
                    if (Name(d,"S") == "T") return ("T",Span(file,Value(d,"T")));
                }
                throw new Nonviable("Unknown media duration.");
            });
            double repeats = options.Choice("RC",1d,v => v is double n and >= 0 && double.IsFinite(n)
                ? n : throw new Nonviable("Negative repeat count."));
            string? alt = null;
            var clip = Dictionary(rendition,"C");
            var levels = new List<Options>();
            var sectionsSeen = new HashSet<Dict>();
            while (Name(clip,"S") == "MCS")
            {
                Charge();
                if (!sectionsSeen.Add(clip!)) throw new Nonviable("Circular section chain.");
                alt ??= LocalText(Value(clip,"Alt"));
                levels.Add(Options.Read(this,clip,"B","E"));
                clip = Dictionary(clip,"D") ?? throw new Nonviable("Missing section source.");
            }
            if (clip != null && Name(clip,"S") != "MCD") throw new Nonviable("Unknown clip subtype.");
            alt ??= LocalText(Value(clip,"Alt"));
            var data = Value(clip,"D") as Dict;
            bool form = data is { Stream:not null } && Name(data,"Type") == "XObject" && Name(data,"Subtype") == "Form";
            if (clip != null && !form && (data is not { Stream:null } || Name(data,"Type") != "Filespec"))
                throw new Nonviable("Missing typed media data.");
            int? asset = Asset(data);
            if (clip != null && asset == null) throw new Nonviable("Unavailable external media.");
            var declared = Value(clip,"CT");
            if (form && declared != null) throw new Nonviable("A form has no content type.");
            string type = form ? "application/pdf" : Text(declared);
            if (declared != null)
            {
                if (declared is byte[] dataType && !dataType.AsSpan().ContainsAnyInRange((byte)128,byte.MaxValue) &&
                    MediaContentType.TryParse(type,out var parsed)) type=parsed;
                else if (file.Version=="2.0") throw new Nonviable("Invalid media content type.");
            }
            var files = Temporary(clip);
            var info = Options.Read(this,clip,"BU");
            // A host can supply the PDF location even for documents opened
            // from streams. The catalog URI entry plays no role in this base.
            // The PDF location is an implicit base only for embedded data.
            // A supplied URL keeps its own address. A file path has no base.
            string? implicitBase = clip != null && info.Get("BU") == null
                ? asset is int source && media.Assets[source].Supplied ? media.Assets[source].SourceUrl : env.DocumentUrl
                : null;
            string? url = info.Choice<string?>("BU",implicitBase,v =>
                v is byte[] bytes && bytes.Length <= 65535 && PdfFile.IsFileUrl(bytes) &&
                PdfMediaPlan.ValidMediaUrl(Text(bytes)) ? System.Text.Encoding.ASCII.GetString(bytes) :
                throw new Nonviable("Invalid media base URL."));
            var player = Player(clip,play,type,files.Allowed,info.Must("BU"),clip == null,
                options.Must("V") ? volume/100.0 : 0,form);
            var sections = new List<PdfMediaSection>();
            if (!form && !type.StartsWith("image/",StringComparison.OrdinalIgnoreCase))
            {
                bool beginRequired = false, endRequired = false;
                foreach (var level in levels)
                {
                    // 13.2.4.3. Propagate each mandatory edge separately
                    // towards the underlying data, then evaluate inside out.
                    beginRequired |= level.Must("B");
                    endRequired |= level.Must("E");
                    sections.Add(new(Offset(level,"B",beginRequired), Offset(level,"E",endRequired)));
                }
                sections.Reverse();
            }
            return new(index,asset,Text(rendition.Get("N")),type,player.Software.Name)
            {
                Identity = owner, Root = file.Dictionary(action.Get("R")), ActionObject = action.Number,
                RenditionObject = rendition.Number, Alternative = alt, Sections = sections.AsReadOnly(),
                TemporaryFile = files.Name, CanUseTemporaryFile = files.Allowed, BaseUrl = player.SupportsBaseUrl ? url : null,
                UserControls = options.Flag("C"), AutoPlay = options.Flag("A",true),
                Volume = Math.Min(volume / 100.0,player.MaxVolume), Fit = options.Number("F",5,5),
                DurationKind = duration.Kind, DurationSeconds = duration.Time, Repeats = repeats,
                Window = Window(Dictionary(rendition,"SP"))
            };
        }
    }
}
