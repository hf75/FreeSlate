using System.Diagnostics;
using System.Text;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Pdf.Scripting;

namespace PdfScriptCheck;

static class ScriptCheck
{
    static int checks;
    static string directory = null!;
    static PdfScriptAdapter adapter = null!;
    static int Main(string[] args)
    {
        if (args.Length != 1) return 2;
        try
        {
            directory = Path.GetFullPath(args[0]);
            adapter = new PdfScriptAdapter(directory);
            Boundaries();
            Denied();
            Watchdog();
            Xfa();
            Actions();
            Fdf();
            Documents();
            Commands();
            Models();
            Rich();
            Limits();
            Check(!AppDomain.CurrentDomain.GetAssemblies().Any(a => a.GetName().Name is "Jint" or "Acornima"),
                "No interpreter in broker");
            Console.WriteLine($"Passed {checks} PDF script checks.");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine($"Check {checks + 1} failed.");
            Console.Error.WriteLine(error);
            return 1;
        }
    }

    static void Check(bool success, string label)
    {
        if (!success) throw new InvalidDataException(label);
        checks++;
        Console.WriteLine($"ok {checks}. {label}");
    }

    static void Reject<T>(Action run, string label) where T : Exception
    {
        try { run(); }
        catch (T) { Check(true, label); return; }
        throw new InvalidDataException(label);
    }

    static void Boundaries()
    {
        Reject<ArgumentException>(() => _ = new PdfScriptAdapter("relative"), "Only absolute local deployment paths");
        Reject<InvalidDataException>(() => ScriptWire.Receive(new MemoryStream([255, 255, 255, 127]), 10),
            "Frame length checked before allocation");
        using var duplicate = new MemoryStream();
        ScriptWire.Send(duplicate, "{\"value\":1,\"value\":2}"u8.ToArray());
        duplicate.Position = 0;
        Reject<JsonException>(() => ScriptWire.Receive(duplicate, 128), "Duplicate response names rejected");
        Reject<InvalidDataException>(() => PdfScriptAdapter.Decode(new byte[65537]), "Program size checked before decode");
        Reject<DecoderFallbackException>(() => PdfScriptAdapter.Decode(new byte[] { 0xff }), "Ill-formed UTF-8 rejected");
        Check(PdfScriptAdapter.Decode(new byte[] { 0xfe, 0xff, 0, 65 }) == "A", "Explicit UTF-16BE signature");
        using var rich = adapter.RichMedia((_, _, _) => true);
        Reject<UnauthorizedAccessException>(() => rich.ExecuteScript(0, "0"u8.ToArray()), "RichMedia needs a grant");
        Check(!rich.AllowScripts(0, 0, [0, null]), "Unlisted script asset blocked");
        Check(rich.AllowScripts(0, 0, [0, 1]), "Ordered RichMedia asset request");
        Reject<UnauthorizedAccessException>(() => rich.ExecuteScript(1, "0"u8.ToArray()), "No script reordering");
    }

    static void Denied()
    {
        const string broken = "/Filter /NoSuchFilter";
        int grants = 0;
        using var doc = Samples.Action("opaque", filter: broken);
        var host = adapter.Actions(_ => { grants++; return false; }, _ => throw new InvalidOperationException());
        Check(!host.Allow(new("Launch", "A", 1, 0, null)) &&
              !host.Allow(new("URI", "A", 1, 0, null)), "Shell and URI requests denied");
        Check(doc.DispatchDocumentAction("OpenAction", host).Blocked.Contains("JavaScript") && grants == 0,
            "Document-open denied before permission and decode");
        Check(doc.DispatchAction(1, 0, "A", host).Blocked.Contains("JavaScript") && grants == 1,
            "Action denial leaves an invalid stream unread");
        using var modelDoc = Samples.Model("opaque", filter: broken);
        using var model = modelDoc.OpenArtwork(0, decoder: Samples.Decode);
        model.AttachRuntime(adapter.Artwork(_ => false));
        model.Activate();
        Check(model.Active && !model.ScriptPlaying && model.Nodes.Count == 0, "Denied 3D program leaves model usable");
        using var richDoc = Samples.Rich("opaque", "opaque", broken);
        using var runtime = adapter.RichMedia((_, _, _) => false);
        using var session = richDoc.OpenRichMedia(0, runtime: runtime);
        session.Activate();
        Check(session.Active && session.Save().State.Count == 0, "Denied RichMedia scripts stay undecoded");
        using var fdf = adapter.FdfActions(_ => true, _ => throw new InvalidOperationException());
        Check(!fdf.Allow(new("JavaScript", "OpenAction", 1, null, null)), "FDF host denies catalog events");
    }

    static PdfScriptResult ActionResult(string script, bool modern = true, string kind = "JavaScript")
    {
        using var doc = Samples.Action(script, modern, kind: kind);
        PdfScriptResult? response = null;
        var grants = new List<string>();
        var host = adapter.Actions(notice => { grants.Add(notice.Type); return true; }, result => response = result);
        var result = doc.DispatchAction(1, 0, "A", host);
        if (response == null || grants.Count != (kind == "Rendition" ? 2 : 1) || grants[^1] != "JavaScript" ||
            response.Accepted != result.Applied.Contains(kind)) throw new InvalidDataException("Action routing failed.");
        return response;
    }

    static void Xfa()
    {
        foreach (bool modern in new[] { false, true })
        {
            using var input = Samples.Xfa(modern);
            var events = new List<string>();
            using var programs = adapter.XfaOpening(item => { events.Add(item.Activity); return true; });
            using var doc = PdfDocument.OpenWithXfaRendering(input, notice => notice.HasAnnotations, programs);
            Check(doc.XfaRendering == PdfXfaRenderingStatus.Rendered && doc.PageCount == 2 &&
                doc.Text(1) == "A-calc!" && doc.Text(2) == "B-calc!", "Isolated XFA calculations, presence and breaks " +
                (modern ? "2.0" : "1.7"));
            Check(events.SequenceEqual(["calculate", "calculate", "validate", "validate", "initialize",
                "initialize", "initialize", "breakBefore", "breakBefore"]), "XFA merge phase order");
        }
        using var formCalc = Samples.Xfa(javascript: false);
        using var noFallback = adapter.XfaOpening(_ => throw new InvalidOperationException());
        using var refused = PdfDocument.OpenWithXfaRendering(formCalc, _ => true, noFallback);
        Check(refused.XfaRendering == PdfXfaRenderingStatus.ScriptDeclined && !refused.UsesXfaLayout,
            "An absent XFA language never selects JavaScript");
    }

    static void Watchdog()
    {
        string stage, profile;
        using (var process = new WorkerProcess(directory))
        {
            stage = process.StagingPath;
            profile = process.ProfilePath;
            Check(Directory.Exists(stage) && Directory.Exists(profile), "Fresh worker staging and profile");
            var budget = TimeSpan.FromSeconds(5);
            Check(ScriptRealm.Exchange(process, null, ref budget).GetProperty("ready").GetInt32() ==
                ScriptWire.Version, "Worker verifies token, job and mitigations before any program");
            // Intentionally wait for a second response without ever supplying a
            // request. This exercises the OS kill path independently of Jint.
            budget = TimeSpan.FromMilliseconds(100);
            Reject<TimeoutException>(() => ScriptRealm.Exchange(process, null, ref budget),
                "A silent worker reaches the hard broker deadline");
            Check(process.ExitCode is not (null or 259), "Watchdog terminated its child process");
        }
        Check(!Directory.Exists(stage) && !Directory.Exists(profile), "Worker staging and profile removed");
        Reject<DirectoryNotFoundException>(() =>
        {
            using var refused = new ScriptRealm(Path.Combine(directory, "absent-fixture"));
        }, "Missing worker fails without a fallback");
    }

    static void Actions()
    {
        foreach (bool modern in new[] { false, true })
        {
            var result = ActionResult("event.value = [1,2,3].reduce((x,y) => x + y, 0) * 7;", modern);
            Check(result.Accepted && result.Value.GetInt32() == 42, "Explicit JavaScript " + (modern ? "2.0" : "1.7"));
        }
        Check(!ActionResult("event.rc = false;").Accepted, "Script veto remains a blocked action");
        Check(ActionResult("event.value = event.type;", kind: "Rendition").Value.GetString() == "Rendition",
            "Rendition and its script authorized separately");
        const string surface = """
            event.value = [typeof System, typeof importNamespace, typeof require, typeof fetch, typeof process,
              typeof XMLHttpRequest, typeof WebSocket, typeof document, typeof window, typeof clr, typeof console,
              typeof File, typeof readFile, typeof app, typeof globalThis.GetType].every(v => v === "undefined");
            """;
        Check(ActionResult(surface).Value.GetBoolean(), "No CLR, modules, application, file, browser or network globals");
        using var slide = Samples.Slide("event.value = presentations[0];");
        int shown = 0;
        var resultSlide = slide.DispatchSlideShow(1, 0, "A", adapter.Slides(_ => true, content =>
        {
            shown++;
            return content.Root.Span.SequenceEqual("local"u8);
        }));
        Check(shown == 1 && resultSlide.Applied.Contains("JavaScript"), "Exact local presentation selected");
        using var other = Samples.Slide("event.value = 'missing';");
        other.DispatchSlideShow(1, 0, "A", adapter.Slides(_ => true, _ => { shown++; return true; }));
        Check(shown == 1, "Unknown slideshow name cannot start content");
    }

    static void Documents()
    {
        foreach (bool modern in new[] { false, true })
        {
            using var doc = Samples.Document(modern);
            var results = new List<PdfScriptResult>();
            var fields = new List<string>();
            using var host = adapter.Document(_ => true, action => { fields.Add(action.Trigger); return true; }, results.Add);
            var views = doc.CreateViewEvents(host);
            Check(results.Count == 0, "Opening a document does not initialize its programs");
            var first = views.Show();
            Check(results.Count == 2 && results[1].Value.GetInt32() == 5 &&
                first.Events.Single(e => e.Trigger == "OpenAction").Action.Blocked.Contains("JavaScript"),
                "Named initialization shares declarations and denies OpenAction " + (modern ? "2.0" : "1.7"));
            views.Show(1);
            doc.DispatchAction(1, 0, "A", host);
            Check(results.Count == 3 && results[2].Value.GetInt32() == 7, "User script sees named definitions once");
            var edit = doc.EditField("code", [" a "], host);
            Check(edit.Accepted && edit.Proposed.SequenceEqual(["a"]) && fields.SequenceEqual(["K", "V", "C", "F"]) &&
                edit.Blocked.Count == 0, "Scalar field event sequence and replacement");
            var invalid = doc.EditField("code", [" bad "], host);
            Check(!invalid.Accepted && invalid.Changed.Count == 0, "Field validation veto rolls back the edit");
            views.Close();
        }
    }

    static void Commands()
    {
        using var doc = Samples.RichCommand();
        using var runtime = adapter.RichMedia((_, _, _) => true);
        using var session = doc.OpenRichMedia(0, runtime: runtime);
        session.Activate();
        var host = runtime.Commands(session, 0, _ => true);
        using var foreign = Samples.RichCommand();
        Check(foreign.DispatchAction(1, 0, "A", host).Blocked.Contains("RichMediaExecute") &&
            session.Save().State.Single().Text == "empty", "No cross-document command replay");
        Check(doc.DispatchAction(1, 0, "A", host).Applied.Contains("RichMediaExecute") &&
            session.Save().State.Single().Text == "test-2-true", "3D command uses the selected global realm and typed values");
        session.Deactivate();
        session.Activate();
        Check(doc.DispatchAction(1, 0, "A", host).Blocked.Contains("RichMediaExecute") &&
            session.Save().State.Single().Text == "empty", "Old command binding expires after reactivation");
        using var denied = Samples.RichCommand("eval");
        using var limited = adapter.RichMedia((_, _, _) => true);
        using var other = denied.OpenRichMedia(0, runtime: limited);
        other.Activate();
        var blocked = limited.Commands(other, 0, _ => true);
        Check(denied.DispatchAction(1, 0, "A", blocked).Blocked.Contains("RichMediaExecute"),
            "Built-in names cannot be called as RichMedia commands");
    }

    static void Fdf()
    {
        const string data = "%FDF-1.2\n1 0 obj\n<< /Version /2.0 /FDF << /JavaScript << " +
            "/Doc [/helper (var x = 1; event.value = event.name;)] /Before (x++; event.value = x;) " +
            "/After (x+=2; event.value = x;) /AfterPermsReady (x+=3; event.value = x;) >> >> >>\n" +
            "endobj\ntrailer << /Root 1 0 R >>\n%%EOF\n";
        using var input = new MemoryStream(Encoding.ASCII.GetBytes(data));
        var fdf = PdfFdfDocument.Open(input);
        using var doc = Samples.Action("0;");
        var results = new List<PdfScriptResult>();
        using var host = adapter.FdfActions(_ => true, results.Add);
        doc.ImportFdf(fdf, host);
        Check(results.Select(r => r.Action.Trigger).SequenceEqual(
            ["FDF.Doc", "FDF.Before", "FDF.After", "FDF.AfterPermsReady"]), "FDF phases preserve order");
        Check(results[0].Value.GetString() == "helper" &&
            results.Skip(1).Select(r => r.Value.GetInt32()).SequenceEqual([2, 4, 7]),
            "One isolated realm per FDF import");
        using var blocked = adapter.FdfActions(a => a.Trigger == "FDF.Doc", results.Add);
        Reject<UnauthorizedAccessException>(() => doc.ImportFdf(fdf, blocked), "Each FDF phase requires authorization");
        Check(results.Count == 5 && !blocked.Allow(new("JavaScript", "FDF.Doc", 1, null, null)),
            "A denial closes the FDF realm");
    }

    static void Models()
    {
        const string program = """
            let frames = 0;
            nodes.push({name:"face", opacity:0.25});
            function onFrame(dt) {
              frames++;
              return [{name:"face", visible:frames > 1, matrix:[1,0,0,0,1,0,0,0,1,dt,frames,0]}];
            }
            """;
        foreach (bool modern in new[] { false, true })
        {
            using var doc = Samples.Model(program, modern);
            using var model = doc.OpenArtwork(0, decoder: Samples.Decode);
            int grants = 0;
            model.AttachRuntime(adapter.Artwork(_ => { grants++; return true; }));
            model.Activate();
            Check(model.ScriptPlaying && model.Nodes["face"].Opacity == .25 && grants == 1,
                "3D initialization " + (modern ? "2.0" : "1.7"));
            model.TickScript(.125);
            Check(model.Nodes["face"].Visible == false && model.Nodes["face"].Matrix?.Origin.X == .125,
                "3D frame clock and transform");
            model.TickScript(.25);
            Check(model.Nodes["face"].Visible == true && model.Nodes["face"].Matrix?.Origin.Y == 2,
                "3D instance state persists");
            model.Deactivate();
            model.Activate();
            model.TickScript(.25);
            Check(grants == 2 && model.Nodes["face"].Matrix?.Origin.Y == 1, "Uninstantiation discards the realm");
        }
        using var bad = Samples.Model("nodes.push({name:'face',opacity:0.8},{name:'invalid',opacity:2});");
        using var session = bad.OpenArtwork(0, decoder: Samples.Decode);
        session.AttachRuntime(adapter.Artwork(_ => true));
        Check(!session.TryActivate() && !session.Active && session.Nodes.Count == 0, "Bad 3D batch rejected atomically");
    }

    static void Rich()
    {
        const string first = "var label = 'first';";
        const string second = """
            label += '-second';
            function onLoadState(item) { if (item.text != null) item.text += '!'; }
            function onSaveState(index, item) { return item ?? {text:label}; }
            """;
        using var doc = Samples.Rich(first, second);
        using var runtime = adapter.RichMedia((media, config, assets) =>
            media == 0 && config == 0 && assets.Count == 2 && assets[0] != assets[1]);
        using var session = doc.OpenRichMedia(0, runtime: runtime);
        session.Activate();
        Check(session.Save().State.Single().Text == "first-second", "RichMedia scripts share ordered declarations");
        session.Restore(new PdfRichBookmark(0, null, [new(0, "opaque", null)]));
        Check(session.Save().State.Single().Text == "opaque!", "RichMedia load and save use data only");
        byte[] binary = [0, 9, 255];
        session.Restore(new PdfRichBookmark(0, null, [new(0, null, binary) { Node = "face" }]));
        binary[0] = 8;
        var saved = session.Save().State.Single();
        Check(saved.Node == "face" && saved.Bytes!.AsSpan().SequenceEqual(new byte[] { 0, 9, 255 }),
            "RichMedia opaque state is copied");
        using var invalid = adapter.RichMedia((_, _, _) => true);
        invalid.AllowScripts(0, 0, [0]);
        invalid.ExecuteScript(0, "function onSaveState(i) { return {index:i+1,text:'x'}; }"u8.ToArray());
        Reject<InvalidDataException>(() => invalid.SaveState(0, new(null, "Sound", 0, null)),
            "No RichMedia state reassignment");
    }

    static void Limits()
    {
        var clock = Stopwatch.StartNew();
        Reject<InvalidDataException>(() => ActionResult("while (true) { }"), "Unbounded loop interrupted");
        Check(clock.Elapsed < TimeSpan.FromSeconds(8), "Hard round-trip bound");
        Reject<InvalidDataException>(() => ActionResult("function loop(){ return loop(); } loop();"),
            "Recursion limit enforced");
        Reject<InvalidDataException>(() => ActionResult("new Array(65537);"), "Array size limit enforced");
        Reject<InvalidDataException>(() => ActionResult("eval('42');"), "String evaluation disabled");
        Reject<InvalidDataException>(() => ActionResult("Function('return 42;')();"), "String function constructor disabled");
        Reject<InvalidDataException>(() => ActionResult("function unused() { return import('fixture'); }"),
            "Dynamic module imports forbidden before execution");
        Reject<InvalidDataException>(() => ActionResult("event.value = 'x'.repeat(70000);"), "Oversized response blocked");
        Reject<InvalidDataException>(() => ActionResult("event.value = {command:'unsupported'};"),
            "Object response cannot leave an action");
        Check(ActionResult("event.value = 42;").Value.GetInt32() == 42, "Fresh realm works after termination");
    }
}
