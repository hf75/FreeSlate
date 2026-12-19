using System.Globalization;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;

static class RichExercise
{
    // Test-double only. Record sizes and dispatch order without interpreting
    // file contents or passing script bytes to the process output.
    sealed class Recorder(bool allow) : IPdfRichMediaRuntime
    {
        public readonly List<string> Calls=[];
        public bool AllowScripts(int index,int config,IReadOnlyList<int?> assets)
        {
            Calls.Add($"request/{index}/{config}/{assets.Count}");
            return allow;
        }
        public void ExecuteScript(int position,ReadOnlyMemory<byte> program) =>
            Calls.Add($"script/{position}/{program.Length}");
        public void LoadState(PdfRichInstance instance,PdfRichState data)
        {
            Calls.Add($"load/{instance.ObjectNumber}/{data.Instance}/{data.Bytes?.Length ?? -1}");
            if (data.Bytes is { Length:>0 }) data.Bytes[0]^=255;
        }
        public PdfRichState? SaveState(int index,PdfRichInstance instance)
        {
            Calls.Add($"save/{instance.ObjectNumber}/{index}");
            return index==0 ? new(index,"host",null) : new(index,null,[42]);
        }
    }

    sealed class CommandProbe(PdfRichMediaSession session,Recorder owner,int instance) : IPdfActionHost
    {
        public bool Allow(PdfActionNotice action) => action.Type=="RichMediaExecute";
        public bool Handle(PdfActionRequest request) =>
            session.AcceptsCommand(owner,instance,request) &&
            request.Media is { Operation:"mark",Arguments:["test",2d,true] };
    }

    static double Num(string s) => double.Parse(s,CultureInfo.InvariantCulture);
    static void Image(PageScene scene,string target)
    {
        if (scene.Width*scene.Height > 10_000_000) throw new InvalidDataException("Media test image limit.");
        using var output = File.Open(target,FileMode.CreateNew,FileAccess.Write);
        output.Write(SkiaScene.Png(scene,.75));
    }

    public static int Run(string[] args,Func<string,PdfDocument> open)
    {
        try
        {
            using var doc = open(args[1]);
            if (args[0] == "alternate")
            {
                if (args.Length == 5)
                {
                    int presentation = int.Parse(args[2]);
                    var name = args[3];
                    if (doc.AlternatePresentations[presentation].Resources.First(r => r.Name == name).Type == "XObject")
                        Image(doc.SlideResourceScene(presentation,name),args[4]);
                    else
                    {
                        var data = doc.ReadSlideResource(presentation,name);
                        using var stream = File.Open(args[4],FileMode.CreateNew,FileAccess.Write);
                        stream.Write(data);
                    }
                }
                Console.WriteLine(JsonSerializer.Serialize(doc.AlternatePresentations));
                return 0;
            }
            int index = int.Parse(args[2]);
            if (args[0] == "media-form")
            {
                Image(doc.MediaFormScene(index,int.Parse(args[3])),args[4]);
                return 0;
            }
            var info = doc.RichMedia(index);
            var alternatives = doc.MediaCandidates(index);
            var host=args[3] is "record" or "refuse" ? new Recorder(args[3]=="record") : null;
            using var session = doc.OpenRichMedia(index,args[3] == "allow",host);
            var log = new List<object>();
            PdfRichBookmark? saved = null;
            void Capture(object? value)
            {
                log.Add(new { session.Active, session.View, session.Configuration, session.State, session.ShowSnapshot, value });
            }
            Capture(null);
            foreach (var input in args.Skip(4))
            {
                object? value = null;
                if (input.StartsWith("file:",StringComparison.Ordinal))
                {
                    var image = doc.RichSnapshot(index,session.View!.Value)!;
                    Image(image,input[5..]);
                }
                else if (input.StartsWith("sheet:",StringComparison.Ordinal))
                    Image(doc.ReadPageForUsage(doc.Media[index].Page,"View").Scene,input[6..]);
                else if (input.StartsWith("back:",StringComparison.Ordinal))
                {
                    if (doc.RichBackdrop(index) is { } backdrop)
                    {
                        value=backdrop.Bounds;
                        Image(backdrop.Scene,input[5..]);
                    }
                }
                else switch (input.Split(':'))
                {
                    case ["activate"]: session.Activate(); break;
                    case ["pages",var selected,var shown]:
                        doc.NotifyArtworkPages(selected=="-" ? null : int.Parse(selected),
                            shown.Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToArray());
                        break;
                    case ["command",var instance,var owner]:
                    {
                        using var other=owner=="foreign" ? open(args[1]) : null;
                        var handler=new CommandProbe(session,owner=="other" ? new Recorder(true) : host!,
                            int.Parse(instance,CultureInfo.InvariantCulture));
                        var outcome=(other??doc).DispatchAction(1,0,"A",handler);
                        value=outcome.Applied.Contains("RichMediaExecute");
                        break;
                    }
                    case ["calls"]: value=host!.Calls.ToArray(); break;
                    case ["select",var c]: session.Activate(int.Parse(c)); break;
                    case ["view",var v]: session.SelectView(int.Parse(v)); break;
                    case ["page",var current,var visible]: session.NotifyPage(current == "1",visible == "1"); break;
                    case ["off"]: session.Deactivate(); break;
                    case ["close"]: doc.Dispose(); break;
                    case ["save"]: saved = session.Save(); break;
                    case ["state"]: saved = session.Save((n,instance) => new(0,instance.Name + n,null)); break;
                    case ["restore"]: session.Restore(saved!); break;
                    case ["time",var t,var start,var end]: value = info.Animation.TimeAt(Num(t),Num(start),Num(end)); break;
                    case ["bounds",var w,var h]: value = info.Presentation.Window.Place(new(0,0,Num(w),Num(h))); break;
                    default: throw new ArgumentException("Unknown RichMedia command.");
                }
                Capture(value);
            }
            Console.WriteLine(JsonSerializer.Serialize(new { info, alternatives, log }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
    }
}
