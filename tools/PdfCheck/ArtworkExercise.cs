using System.Globalization;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;

static class ArtworkExercise
{
    sealed class Host(PdfDocument doc,PdfArtworkSession session) : IPdfActionHost
    {
        public bool Applied { get; private set; }
        public bool Allow(PdfActionNotice action) => action.Type=="GoTo3DView";
        public bool Handle(PdfActionRequest request) => Applied=doc.ApplyArtworkCommand(request,session);
    }
    // Synthetic callbacks only. The fixture checks opaque bytes and exercises
    // transitions without evaluating any program text.
    sealed class ScriptHost(string mode,PdfArtworkSession session) : IPdfArtworkRuntime
    {
        public int Asked,Created,Frames,Released;
        public bool AllowScript(PdfArtwork art)
        {
            Asked++;
            if (mode=="reenter") session.Activate();
            return mode!="deny";
        }

        public IPdfArtworkScript Instantiate(PdfArtwork art,ReadOnlyMemory<byte> data)
        {
            Created++;
            if (!data.Span.SequenceEqual(new byte[] { 0,1,2,255 }))
                throw new InvalidDataException("Unexpected synthetic program bytes.");
            return new Script(this,mode);
        }

        sealed class Script(ScriptHost host,string mode) : IPdfArtworkScript
        {
            public bool Animated => mode!="static";
            public IReadOnlyList<PdfArtworkNode> Initial => [new("face",Opacity:.35)];
            public IReadOnlyList<PdfArtworkNode> Frame(double elapsed)
            {
                host.Frames++;
                if (mode=="invalid") return [new("face",Visible:false),new("root",Opacity:double.NaN)];
                return [new("face",Visible:elapsed<1)];
            }
            public void Dispose() => host.Released++;
        }
    }

    // An opt-in test decoder for the STEP boundary, not a CAD parser. Each
    // comma-separated field represents a decoded part's AP 242 identifier.
    static PdfArtworkModel? StepDecoder(string format,ReadOnlyMemory<byte> data)
    {
        if (!format.StartsWith("STEP",StringComparison.Ordinal) || data.Length>256)
            throw new InvalidDataException("Expected a synthetic STEP instance.");
        var ids=System.Text.Encoding.ASCII.GetString(data.Span).Split(',');
        var mesh=new PdfArtworkMesh([new(-3,-3,3),new(0,3,3),new(3,-3,3)],[0,1,2],new(1,0,0));
        return new(ids.Select(id=>new PdfArtworkPart(id.TrimStart('!'),null,PdfMatrix3.Identity,[mesh])
            { Identifier=id.StartsWith('!') ? null : id }).ToArray());
    }

    static double Num(string s) => double.Parse(s,CultureInfo.InvariantCulture);
    static void Image(PageScene scene,string target)
    {
        if (scene.Width*scene.Height > 10_000_000) throw new InvalidDataException("Media test image limit.");
        using var output=File.Open(target,FileMode.CreateNew,FileAccess.Write);
        output.Write(SkiaScene.Png(scene,.75));
    }

    public static int Run(string[] args,Func<string,PdfDocument> open)
    {
        try
        {
            using var doc=open(args[1]);
            int index=int.Parse(args[2]);
            bool pages=args[3]=="allow";
            bool stepHost=args.Length>4 && args[4]=="step-host";
            var sessions=new Dictionary<int,PdfArtworkSession>();
            PdfArtworkSession Session(int i)
            {
                if (!sessions.TryGetValue(i,out var current)) sessions[i]=current=doc.OpenArtwork(i,pages,stepHost ? StepDecoder : null);
                return current;
            }
            var s=Session(index);
            ScriptHost? runtime=null;
            var info=s.Artwork;
            var log=new List<object>();
            void Capture(object? value)
            {
                log.Add(new { s.Active,s.Playing,s.Time,s.Status, s.OverlayVisible,s.AtPreset,s.View,s.Zoom,
                    s.ScriptPlaying,script=runtime==null ? null : new { runtime.Asked,runtime.Created,runtime.Frames,runtime.Released },
                    s.Camera, s.Projection, s.SectionPlaneSize, currentName=s.Current?.Name, nodes=s.Nodes.Values.ToArray(),poses=s.Active ? s.Poses() : [],
                    s.Comments,s.ChangedComments,measurements=s.Measurements.Select(m=>m.Label).ToArray(),
                    warnings=s.Model?.Warnings,value });
            }
            Capture(null);
            foreach (var input in args.Skip(stepHost ? 5 : 4))
            {
                object? value=null;
                if (input.StartsWith("file:",StringComparison.Ordinal))
                    Image(s.Scene(512,512),input[5..]);
                else if (input.StartsWith("page:",StringComparison.Ordinal))
                    Image(doc.DisplayPage(doc.Media[index].Page).Scene,input[5..]);
                else if (input.StartsWith("paper:",StringComparison.Ordinal))
                    Image(doc.ReadPageForUsage(doc.Media[index].Page,"Print").Scene,input[6..]);
                else if (input.StartsWith("print:",StringComparison.Ordinal))
                    Image(doc.ReadArtworkOutputPage(doc.Media[index].Page).Scene,input[6..]);
                else if (input.StartsWith("poster:",StringComparison.Ordinal))
                {
                    var fields=input.Split(':',5);
                    var poster=new PdfArtworkPosterEdit(index,fields[1]!="keep",int.Parse(fields[2]),int.Parse(fields[3]))
                    {
                        Rasterize=fields[1] switch
                        {
                            "scene"=>ArtworkPosterRenderer.Render,
                            "bad"=>(_,_,_,_)=>[1,2,3,4],
                            _=>null
                        }
                    };
                    using var data=new MemoryStream();
                    doc.WriteIncrementalCopy(data,new PdfRevisionEdit { ArtworkPoster=poster },
                        new CancellationToken(fields[1]=="cancel"));
                    using var output=File.Open(fields[4],FileMode.CreateNew,FileAccess.Write);
                    data.WriteTo(output);
                }
                else if (input.StartsWith("overlay:",StringComparison.Ordinal))
                    Image(s.Overlay() ?? throw new InvalidOperationException("No overlay."),input[8..]);
                else if (input.StartsWith("raw:",StringComparison.Ordinal))
                {
                    int split=input.IndexOf(':',4);
                    var sizes=input[4..split].Split('x');
                    int width=int.Parse(sizes[0]),height=int.Parse(sizes[1]);
                    if (s.Model==null) throw new InvalidOperationException("No 3D model.");
                    var data=new FreeSlate.Pdf.ArtworkRaster(s,width,height,default).Render();
                    using var output=File.Open(input[(split+1)..],FileMode.CreateNew,FileAccess.Write);
                    output.Write(FreeSlate.Metafiles.Png.Encode(width,height,data));
                }
                else switch (input.Split(':'))
                {
                    case ["action",var page,var owner,var trigger]:
                        var host=new Host(doc,s);
                        doc.DispatchAction(int.Parse(page),int.Parse(owner),trigger,host);
                        value=host.Applied;
                        break;
                    case ["dimensions",var config,var usage,var scale]:
                        doc.ConfigureLayers(int.Parse(config),"View",Num(scale));
                        var scene=doc.ReadPageForUsage(doc.Media[index].Page,usage).Scene;
                        var posterSizes=new List<int[]>();
                        void Inspect(IEnumerable<VectorMark> marks)
                        {
                            foreach (var mark in marks)
                                if (mark is VectorGroup group) Inspect(group.Children);
                                else if (mark is VectorImage { Jpeg:false } picture)
                                {
                                    var bytes=picture.Bytes;
                                    posterSizes.Add([System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(16)),
                                        System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(20))]);
                                }
                        }
                        foreach (var canvas in scene.Items.OfType<VectorCanvas>()) Inspect(canvas.Marks);
                        value=posterSizes;
                        break;
                    case ["runtime",var policy]:
                        if (policy!="same") runtime=new ScriptHost(policy,s);
                        s.AttachRuntime(runtime ?? throw new InvalidOperationException("No script host."));
                        break;
                    case ["script",var moment]: s.TickScript(Num(moment)); break;
                    case ["reject-frame"]:
                        try { s.TickScript(2); value=false; }
                        catch (InvalidDataException) { value=true; }
                        break;
                    case ["activate"]: s.Activate(); break;
                    case ["try"]: value=s.TryActivate(); break;
                    case ["resource",var key]: value=doc.ReadArtworkResource(index,key); break;
                    case ["deactivate"]: s.Deactivate(); break;
                    case ["open",var id]: index=int.Parse(id); s=Session(index); break;
                    case ["view",var id]: s.SelectView(id=="-" ? null : int.Parse(id)); break;
                    case ["notify",var a,var b]: s.NotifyPage(a=="1",b=="1"); break;
                    case ["pages",var current,var visible]:
                        doc.NotifyArtworkPages(current=="-" ? null : int.Parse(current),
                            visible.Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToArray());
                        break;
                    case ["map",var x,var y,var z]:
                        value=doc.ArtworkMap(index)?.Locate(Num(x),Num(y),Num(z)); break;
                    case ["play"]: s.Play(); break;
                    case ["pause"]: s.Play(false); break;
                    case ["time",var time]: s.Tick(Num(time)); break;
                    case ["visible",var name,var flag]: s.SetNode(new(name,Visible:flag=="1")); break;
                    case ["opacity",var name,var alpha]: s.SetNode(new(name,Opacity:Num(alpha))); break;
                    case ["node",var name]: value=s.ReadNodeData(name); break;
                    case ["distance",var x]: value=s.Artwork.Units.Display(Num(x)); break;
                    case ["point",var x,var y,var z]: value=s.Project(new(Num(x),Num(y),Num(z))); break;
                    case ["nav",var a,var b,var c,var x,var y,var f]:
                        s.Navigate(Num(a),Num(b),Num(c),Num(x),Num(y),Num(f)); break;
                    case ["close"]: doc.Dispose(); break;
                    case ["dispose"]: s.Dispose(); break;
                    default: throw new ArgumentException("3D test command.");
                }
                Capture(value);
            }
            Console.WriteLine(JsonSerializer.Serialize(new { info, log }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
    }
}
