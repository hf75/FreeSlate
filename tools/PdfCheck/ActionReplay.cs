using System.Globalization;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;

// Inert, opt-in action sink. Never sends a request or writes a payload.
sealed class ActionReplay(HashSet<string> allowed) : IPdfActionHost
{
    // Keep ordinary nested output for small trees. For long chains,
    // provide every occurrence and its parent without an unbounded JSON stack.
    internal static object? Describe(PdfAction? root)
    {
        if (root==null) return null;
        static PdfAction Short(PdfAction step,int depth) =>
            step.Next.Count==0 ? step : step with { Next=depth==0 ? [] : step.Next.Select(n=>Short(n,depth-1)).ToArray() };
        var rows=new List<(PdfAction Action,int Parent,int Depth)>();
        var pending=new Stack<(PdfAction Action,int Parent,int Depth)>();
        pending.Push((root,-1,0));
        bool deep=false;
        while (pending.TryPop(out var item))
        {
            int parent=rows.Count;
            rows.Add(item);
            if (item.Depth>16) deep=true;
            for (int i=item.Action.Next.Count-1;i>=0;i--)
                pending.Push((item.Action.Next[i],parent,item.Depth+1));
        }
        if (!deep) return root;
        return new
        {
            root.Trigger,root.AnnotationIndex,root.Type,root.Name,root.Destination,root.Uri,root.LayerChanges,
            root.PreserveRadioGroups,Short(root,16).Next,Truncated=true,
            FlatActions=rows.Select(r=>new { r.Parent,r.Depth,Action=r.Action with { Next=[] } })
        };
    }

    CancellationTokenSource? abort;
    readonly List<PdfActionNotice> offered = [];
    readonly List<object> received = [];
    PdfActionRequest? last;

    public bool Allow(PdfActionNotice item)
    {
        offered.Add(item);
        return allowed.Contains(item.Type);
    }
    public bool Handle(PdfActionRequest r)
    {
        abort?.Cancel();
        last=r;
        received.Add(new
        {
            r.Action, r.Name, r.Destination, r.DestinationName, r.LegacyName, r.StructureId, r.NewWindow,
            r.Index, r.BeadIndex, r.Media, r.Targets, r.Flags, r.Fields, r.StructureView, r.DestinationKey,
            ScriptLength = r.Script?.Length, FileLength = r.File?.Length, AddressLength = r.Address?.Length,
            Platforms = r.Platforms.Select(p => new { p.Platform,p.Operation, HasParameters = p.Parameters.Length > 0 })
        });
        return true;
    }

    static void Raster(PdfDocument doc,string output,IEnumerable<string> steps)
    {
        var old = new PdfSlide(doc.Scene(1),120,90);
        var next = new PdfSlide(doc.Scene(2),120,90);
        var effect = doc.PageTransition(2) ?? throw new InvalidDataException("Missing transition.");
        var pixels = new int[120*90];
        using var buffer = File.Open(output,FileMode.CreateNew,FileAccess.Write);
        foreach (var value in steps)
        {
            next.DrawTransition(old,effect,double.Parse(value,CultureInfo.InvariantCulture),pixels);
            buffer.Write(System.Runtime.InteropServices.MemoryMarshal.AsBytes(pixels.AsSpan()));
        }
    }

    public static int Run(string[] args,Func<string,PdfDocument> open)
    {
        try
        {
            using var doc = open(args[1]);
            if (args[0] == "transition")
            {
                Raster(doc,args[2],args.Skip(3));
                return 0;
            }
            var replay = new ActionReplay(new(args[2].Split(','),StringComparer.Ordinal));
            var host = args[2] == "-" ? null : replay;
            using var target = args.Length>=5 && args[3]=="--target" ? open(args[4]) : null;
            var states = new List<object>();
            var trace=new List<object>();
            if (args.Contains("capture"))
                doc.ActionTransition+=(page,effect)=>
                {
                    if (trace.Count>=128) throw new InvalidDataException("Too many transition samples.");
                    var slide=new PdfSlide(doc.ReadPage(page).Scene,120,90);
                    trace.Add(new { page,effect.Style,layers=doc.Layers.Select(g=>g.Visible).ToArray(),
                        hidden=doc.AnnotationVisibilityChanges,pixel=(uint)slide.Pixels.Span[45*120+60] });
                };
            var tracker = doc.CreateViewEvents(host);
            PdfDocument.Presentation? show = null;
            try
            {
                foreach (string command in args.Skip(target==null ? 3 : 5))
                {
                    object? outcome = null;
                    switch (command.Split(':'))
                    {
                        case ["address",var address]:
                            doc.DocumentAddress=new Uri(Uri.UnescapeDataString(address),UriKind.Absolute);
                            break;
                        case ["matches",var property,var expected] when replay.last is { } item:
                            string? actual=property switch
                            {
                                "URI"=>item.Address, "JavaScript"=>item.Script,
                                _=>throw new ArgumentException("Unknown property.")
                            };
                            outcome=actual==Uri.UnescapeDataString(expected);
                            break;
                        case ["launch",var platform,var kind] when replay.last is { } launch:
                            var choice=launch.SelectLaunchTarget(platform,Enum.Parse<PdfLaunchKind>(kind));
                            outcome=choice==null ? null : new { choice.Platform, choice.Operation, choice.NewWindow,
                                FileBytes=choice.FileBytes?.Length, DirectoryBytes=choice.DirectoryBytes?.Length,
                                ParameterBytes=choice.ParameterBytes?.Length };
                            break;
                        case ["resolve"] when target!=null && replay.last is { } request:
                            outcome=target.ResolveRemoteDestination(request);
                            break;
                        case ["child",var step] when target!=null && replay.last is { } child:
                            outcome=target.ResolveEmbeddedTarget(child.Targets[int.Parse(step)]);
                            break;
                        case ["pointer",var kindText,var pageText,var indexText,var x,var y]:
                            outcome=doc.DispatchAnnotationInput(Enum.Parse<PdfAnnotationInput>(kindText),
                                new PdfAnnotationRef(int.Parse(pageText),int.Parse(indexText)),
                                new PdfPointerPosition(double.Parse(x,CultureInfo.InvariantCulture),
                                    double.Parse(y,CultureInfo.InvariantCulture)),host);
                            break;
                        case ["capture"]: outcome=trace.ToArray(); trace.Clear(); break;
                        case ["start",var n]:
                            show = doc.StartPresentation(int.Parse(n),host);
                            outcome = show.Frame;
                            break;
                        case ["stop"]: show!.Dispose(); show = null; break;
                        case ["forward"]: outcome = show!.Step(); break;
                        case ["back"]: outcome = show!.Step(true); break;
                        case ["jump",var s]: outcome = show!.GoTo(int.Parse(s)); break;
                        case ["wait",var t]: outcome = show!.Elapse(double.Parse(t,CultureInfo.InvariantCulture)); break;
                        case ["close"]: outcome = tracker.Close(); break;
                        case ["view",var page]: outcome = tracker.Show(int.Parse(page)); break;
                        case ["view",var p,var pages]: outcome = tracker.Show(int.Parse(p),
                            pages.Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse)); break;
                        case ["abort",var on]:
                            using (var cancellation=new CancellationTokenSource())
                            {
                                replay.abort=cancellation;
                                try { outcome=doc.DispatchDocumentAction(on,replay,1,cancellation.Token); }
                                catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
                                {
                                    outcome=new { Cancelled=true };
                                }
                                finally { replay.abort=null; }
                            }
                            break;
                        case ["doc",var trigger]:
                            outcome = host == null ? doc.ApplyLocalDocumentAction(trigger) : doc.DispatchDocumentAction(trigger,host);
                            break;
                        case ["act",var input,var a,var key]:
                            int number = int.Parse(input);
                            int? index = a == "-" ? null : int.Parse(a);
                            outcome = host == null ? doc.ApplyLocalAction(number,index,key) : doc.DispatchAction(number,index,key,host);
                            break;
                        default: throw new ArgumentException("Unknown replay command.");
                    }
                    states.Add(new { outcome, layers = doc.Layers.Select(g => g.Visible).ToArray(),
                        hidden = doc.AnnotationVisibilityChanges });
                }
            }
            finally { show?.Dispose(); }
            Console.WriteLine(JsonSerializer.Serialize(new { states, replay.offered,replay.received }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
    }
}
