using System.Text.Json;
using FreeSlate;

// Portable test double. Decisions come only from the command-line test mode
// and occurrence metadata. No program source is interpreted or printed.
static class XfaOpeningExercise
{
    sealed class Recorder(string mode, CancellationTokenSource cancellation) : IPdfXfaRenderingScripts
    {
        public readonly List<PdfXfaScriptNotice> Calls = [];
        public int Received { get; private set; }

        public bool Allow(PdfXfaScriptNotice action)
        {
            Calls.Add(action);
            return mode != "refuse-script" || Calls.Count < 2;
        }

        public PdfXfaScriptResult Run(PdfXfaScriptRequest request)
        {
            Received++;
            if (mode == "invalid" && Received == 2) return new(Presence: "invalid");
            if (mode == "cancel") cancellation.Cancel();
            return request.Action.Activity switch
            {
                "calculate" => new(Value: (request.RawValue ?? "") + "-calc"),
                "validate" => new(Decision: mode != "reject"),
                "breakBefore" or "breakAfter" => new(Decision: request.Action.Instance == 1),
                "initialize" when request.Action.Path.Contains("hide[", StringComparison.Ordinal) => new(Presence: "hidden"),
                "initialize" => new(Value: request.RawValue == null ? null : request.RawValue + "-init"),
                _ => throw new InvalidOperationException("Unexpected opening event.")
            };
        }
    }

    public static int Run(string path, string mode, string? password)
    {
        if (mode is not ("render" or "decline" or "record" or "refuse-script" or "invalid" or "cancel" or "reject"))
            return 2;
        try
        {
            using var cancellation = new CancellationTokenSource();
            using var input = File.OpenRead(path);
            PdfXfaRenderingNotice? notice = null;
            var host = new Recorder(mode, cancellation);
            using var doc = PdfDocument.OpenWithXfaRendering(input, item =>
            {
                notice = item;
                return mode != "decline";
            }, mode is "render" or "decline" ? null : host, password, cancellation.Token);
            var pages = new List<object>();
            if (doc.AccessRights.CanCopy)
                for (int i = 1; i <= doc.PageCount; i++)
                {
                    var (width, height) = doc.Size(i);
                    var page = doc.ReadPage(i);
                    pages.Add(new { width, height, page.Text, page.Annotations, page.Glyphs.Count });
                }
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                status = doc.XfaRendering.ToString(), doc.UsesXfaLayout, doc.PageCount, notice, host.Calls,
                host.Received, pages, doc.Warnings
            }));
            return 0;
        }
        catch (OperationCanceledException) { return 3; }
        catch (Exception error) { Console.Error.WriteLine(error.Message); return 2; }
    }
}
