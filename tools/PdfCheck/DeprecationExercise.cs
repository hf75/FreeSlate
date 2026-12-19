using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;

// Synthetic checks for the two opt-in policies. No host consumes a payload
// and candidate revisions are written only into temporary memory.
static class DeprecationExercise
{
    sealed class Observer : IPdfActionHost, IPdfSlideShowHost
    {
        public readonly List<string> Offered = [];
        public bool Allow(PdfActionNotice action)
        {
            Offered.Add(action.Type);
            return false;
        }
        public string? Select(PdfActionRequest script, IReadOnlyList<PdfAlternatePresentation> presentations) =>
            throw new InvalidOperationException("Unexpected slideshow selection.");
        public bool Start(PdfSlideShowContent content) =>
            throw new InvalidOperationException("Unexpected slideshow start.");
        public bool Handle(PdfActionRequest request) =>
            throw new InvalidOperationException("Unexpected delivery after action refusal.");
    }

    static object Coverage(PageScene scene)
    {
        if (scene.Width is <=0 or >1024 || scene.Height is <=0 or >1024)
            throw new InvalidDataException("Policy test page too large.");
        using var bitmap = SKBitmap.Decode(SkiaScene.Png(scene, .75, (int)Math.Ceiling(scene.Width),
            (int)Math.Ceiling(scene.Height)));
        var pixels = bitmap.Pixels;
        return new
        {
            ink = pixels.Count(p => p.Alpha > 0 && (p.Red < 240 || p.Green < 240 || p.Blue < 240)),
            red = pixels.Count(p => p.Alpha > 0 && p.Red > 245 && p.Green < 10 && p.Blue < 10)
        };
    }

    static object Read(string path, string? password, int index, Pdf20ReadingPolicy policy)
    {
        using var doc = PdfDocument.Open(path, password, policy);
        var page = doc.ReadPage(1);
        var areas = doc.AnnotationAreas(1);
        var printed = doc.ReadArtworkOutputPage(1);
        var host = new Observer();
        var result = index == -2 ? doc.DispatchSlideShow(1, 0, "A", host) :
            index < 0 ? doc.DispatchDocumentAction("OpenAction", host) :
            doc.DispatchAction(1, index, "A", host);
        var input = index < 0 ? null : doc.DispatchAnnotationInput(PdfAnnotationInput.Activate, new(1, index));
        return new
        {
            doc.Version, doc.HasXfa, doc.UsesXfaLayout,
            packets = doc.XfaPackets.Count, values = doc.XfaValues.Count,
            fields = doc.Fields.Select(f => f.Values.Count).ToArray(), size = page.Text.Length,
            view = Coverage(page.Scene), print = Coverage(printed.Scene),
            resources = Enumerable.Range(0, doc.Media.Count).Where(i => doc.Media[i].Type == "3D")
                .Select(i => doc.Artwork(i).Resources.Count).ToArray(),
            annotations = page.Annotations.Count, areas = areas.Select(a => a.Subtype),
            activated = input?.Activated != null, direct = input?.MediaIndex,
            media = doc.Media.Select(m => m.Type).ToArray(), slides = doc.AlternatePresentations.Count,
            host.Offered, result.Blocked
        };
    }

    static object Write(string path, string? password, string mode, Pdf20WritingPolicy policy, bool check = true)
    {
        using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: >0 } cert
            ? X509Certificate2.CreateFromPemFile(cert, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
        using var input = File.OpenRead(path);
        using var doc = recipient == null ? PdfDocument.Open(input, password) :
            PdfDocument.OpenWithCertificate(input, recipient);
        using var output = new MemoryStream();
        try
        {
            if (mode == "field") doc.SetFieldValue(doc.Fields.Single().Name, "changed");
            var edit = new PdfRevisionEdit
            {
                SaveFormValues = mode == "field",
                Captures = mode == "capture" ? [new()
                {
                    Pages = [1], Data = "supplied"u8.ToArray(),
                    Sources = [new("https://offline.invalid/example")]
                }] : null,
                TargetVersion = mode == "upgrade" ? "2.0" : null,
                Pages = mode == "rotate" ? [new(1) { Rotation = 90 }] : null
            };
            PdfValidationReport result;
            if (check) result = doc.WriteCheckedIncrementalCopy(policy, output, edit, password, recipient);
            else
            {
                doc.WriteIncrementalCopy(output, edit);
                output.Position = 0;
                result = PdfDocument.Validate(output, password);
            }
            output.Position = 0;
            using var reopened = recipient == null ? PdfDocument.Open(output, password) :
                PdfDocument.OpenWithCertificate(output, recipient, Pdf20ReadingPolicy.IgnoreSelectedDeprecations);
            return new
            {
                status = "written", output.Length, reopened.Version, result.RevisionCount,
                deprecated = result.DeprecatedFeatures.Select(d => d.Role + "/" + d.Key),
                changed = mode == "field" && reopened.Fields.Single().Values.Contains("changed")
            };
        }
        catch (Exception ex) when (ex is InvalidDataException or UnauthorizedAccessException or
            ArgumentException or NotSupportedException)
        {
            return new { status = ex.GetType().Name, output.Length, ex.Message };
        }
    }

    public static int Run(string[] args, string? password)
    {
        if (args.Length != 3) return 2;
        try
        {
            if (args[2].StartsWith("profile-", StringComparison.Ordinal))
                return ProfileExercise.Run(args[1], args[2][8..], password);
            object response;
            if (int.TryParse(args[2], out var index))
                response = new
                {
                    ordinary = Read(args[1], password, index, Pdf20ReadingPolicy.Compatibility),
                    strict = Read(args[1], password, index, Pdf20ReadingPolicy.IgnoreLegacyFormsAndMedia)
                };
            else if (args[2] is "copy" or "upgrade" or "rotate" or "field" or "capture")
                response = new
                {
                    ordinary = Write(args[1], password, args[2], Pdf20WritingPolicy.Compatibility),
                    strict = Write(args[1], password, args[2], Pdf20WritingPolicy.RejectKnownDeprecations),
                    originalWriter = args[2] == "field" ? Write(args[1], password, args[2],
                        Pdf20WritingPolicy.Compatibility, check: false) : null
                };
            else return 2;
            Console.WriteLine(JsonSerializer.Serialize(response));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
    }
}
