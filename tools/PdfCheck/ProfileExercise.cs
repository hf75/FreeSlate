using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;

// No file target or platform operation is used. The observer retains only
// the names of the action types and the shape of the proposed requests.
static class ProfileExercise
{
    sealed class Observer : IPdfActionHost
    {
        public readonly List<string> Offered = [];
        public readonly List<object> Delivered = [];

        public bool Allow(PdfActionNotice action)
        {
            Offered.Add(action.Type);
            return action.Type is "Launch" or "ImportData";
        }

        public bool Handle(PdfActionRequest request)
        {
            Delivered.Add(new
            {
                request.Action.Type, request.Action.Trigger,
                platforms = request.Platforms.Count,
                selected = request.SelectLaunchTarget("Win", PdfLaunchKind.Pdf)?.Platform,
                portable = request.File is "portable.pdf" or "portable.fdf"
            });
            return true;
        }
    }

    static object Sample(PageScene scene)
    {
        if (scene.Width is <=0 or >1024 || scene.Height is <=0 or >1024)
            throw new InvalidDataException("Profile test page too large.");
        using var bitmap = SKBitmap.Decode(SkiaScene.Png(scene, .75, (int)Math.Ceiling(scene.Width),
            (int)Math.Ceiling(scene.Height)));
        var point = bitmap.GetPixel(bitmap.Width / 2, bitmap.Height / 2);
        return new
        {
            scene.Width, scene.Height, point.Red, point.Green, point.Blue,
            ink = bitmap.Pixels.Count(p => p.Alpha > 0 && (p.Red < 240 || p.Green < 240 || p.Blue < 240))
        };
    }

    static object Read(string path, string? password, string mode, Pdf20ReadingPolicy policy)
    {
        using var input = File.OpenRead(path);
        using var doc = PdfDocument.Open(input, password, policy);
        if (!doc.AccessRights.CanCopy) throw new UnauthorizedAccessException("Extraction prohibited.");
        switch (mode)
        {
            case "info":
                return new
                {
                    raw = doc.DocumentInfo.Count, title = doc.Title.Length, author = doc.Author.Length,
                    creator = doc.Creator.Length, producer = doc.Producer.Length, subject = doc.Subject.Length,
                    keywords = doc.Keywords.Length, created = doc.CreationDate.Length, modified = doc.ModificationDate.Length,
                    selected = doc.MetadataChoices.ToDictionary(c => c.Name, c => new { c.Selected, c.Reason, c.Comparison })
                };
            case "bounds":
                var prefs = doc.ViewerPreferences;
                return new
                {
                    prefs.ViewArea, prefs.ViewClip, prefs.PrintArea, prefs.PrintClip, prefs.PrintScaling,
                    prefs.NumCopies, prefs.Direction, doc.PrintPreset.Duplex,
                    view = Sample(doc.ReadPreferredPage(1).Scene),
                    print = Sample(doc.ReadPreferredPage(1, true).Scene)
                };
            case "paint":
            case "screen":
                return new
                {
                    view = Sample(doc.Scene(1)),
                    print = Sample(doc.ReadPreferredPage(1, true).Scene),
                    dots = mode == "screen"
                        ? doc.ScreenHalftone(1, "G", 72, 2, [0, 65535]).Select(x => (int)x).ToArray() : null
                };
            case "traps":
                object Plate(PdfPlateOptions job)
                {
                    try
                    {
                        var ink=doc.RenderPlate(1, "Cyan", job).Ink;
                        return new { status="ok", sample=(int)ink[ink.Length/2] };
                    }
                    catch (Exception ex) when (ex is NotSupportedException or InvalidOperationException or
                        ArgumentException or InvalidDataException)
                    {
                        return new { status=ex.GetType().Name };
                    }
                }
                var print = new PdfPlateOptions { Dpi=72 };
                return new
                {
                    view = Sample(doc.Scene(1)), print = Sample(doc.ReadPreferredPage(1, true).Scene),
                    raw = doc.TrapNetworks(1).Select(t => t.Status).ToArray(),
                    normal = Plate(print), named = Plate(print with { TrapAppearance="Dark" }),
                    omitted = Plate(print with { OmitStoredTraps=true }),
                    supplied = Plate(print with { Trapping=new(1) })
                };
            case "plates":
                var options = new PdfPlateOptions { Dpi=72 };
                var proof = doc.SimulateSeparations(1, options);
                var plates = doc.RenderPlates(1, options);
                using (var stream = new MemoryStream())
                {
                    var sheet = doc.WritePostScript(stream, new() { Dpi=72 }, [1]).Single();
                    return new
                    {
                        stored = doc.PageSeparations(1).Select(s => s.DeviceColorant).ToArray(),
                        rendered = plates.Select(p => p.Colorant).ToArray(),
                        proof.Colorants, sheet.PressProof,
                        cyan = (int)doc.RenderPlate(1, "Cyan", options).Ink[0],
                        total = plates.Select(p => p.Ink.Sum(x => (long)x)).ToArray()
                    };
                }
            case "opi":
                var proxy = doc.OpiProxy(5);
                var sample = Sample(doc.Scene(1));
                string state;
                try
                {
                    var data = doc.PrepareOpiImage(5,new(7,9,1,8,new byte[63]));
                    state = data.Samples.Length==0 ? "empty":"prepared";
                }
                catch (NotSupportedException) { state="disabled"; }
                return new { state, proxy.Attributes.Version, sample };
            case "file-recipient":
                using (var cert = X509Certificate2.CreateFromPemFile(
                    Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") ??
                        throw new ArgumentException("Expected a synthetic PDF test recipient."),
                    Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")))
                {
                    int Count(int index, bool request)
                    {
                        try
                        {
                            return request ? doc.ReadAttachment(index, cert).Length : doc.ReadAttachment(index).Length;
                        }
                        catch (UnauthorizedAccessException) { return -1; }
                        catch (NotSupportedException) { return -2; }
                    }
                    return doc.Attachments.Select(a => new
                    {
                        before = Count(a.Index, false), authorized = Count(a.Index, true), after = Count(a.Index, false)
                    }).ToArray();
                }
            case "file-attachment":
                object ReadAttachment(PdfAttachment item)
                {
                    int? fork = doc.ReadAttachmentResourceFork(item.Index)?.Length;
                    object Attempt(bool verify)
                    {
                        try
                        {
                            if (verify) return new { size = doc.VerifyAttachment(item.Index).SizeMatches };
                            return new { length = doc.ReadAttachment(item.Index).Length };
                        }
                        catch (Exception ex) when (ex is NotSupportedException or UnauthorizedAccessException)
                        {
                            return new { status = ex.GetType().Name };
                        }
                    }
                    return new
                    {
                        item.Index, item.StreamKeys, item.RelatedTo, rawFork = item.Mac?.HasResourceFork,
                        names = item.FileNames.Keys.ToArray(), fork, read = Attempt(false), verify = Attempt(true)
                    };
                }
                return new
                {
                    entries = doc.Attachments.Select(ReadAttachment).ToArray(),
                    specs = doc.EnumerateFileSpecifications().Select(s => new
                        { s.EmbeddedKeys, s.RelatedKeys }).ToArray()
                };
            case "file-stream":
                return new { pixels = Sample(doc.Scene(1)), warnings = doc.Warnings.Count };
            case "file-lexicon":
                var reading = doc.AccessibilityContent(1);
                return new { text = reading.Text.Length, hints = reading.Pronunciations.Count };
            case "file-screen":
                var media = doc.Media.Single();
                var choice = doc.MediaCandidates(0).FirstOrDefault(candidate => candidate.Plan != null)?.Plan;
                return new
                {
                    media.Type, assets = media.Assets.Count, pending = doc.PendingMedia(0).Count,
                    payload = choice?.AssetIndex is int selected ? doc.ReadMediaAsset(0, selected).Length : (int?)null
                };
            case "file-collection":
                using (var child = doc.OpenCollectionItem(0))
                {
                    return new { host = doc.Version, child.Version, raw = child.DocumentInfo.Count, title = child.Title.Length };
                }
            case "file-reference":
                return new
                {
                    host = doc.Version, proxy = Sample(doc.Scene(1)),
                    pixels = Sample(doc.ReadPageWithReferences(1, [new(5)]).Scene),
                    warnings = doc.Warnings.Count
                };
            case "targets":
                var host = new Observer();
                var catalog = doc.DispatchDocumentAction("OpenAction", host);
                var primary = doc.DispatchAction(1, 0, "A", host);
                var additional = doc.DispatchAction(1, 0, "D", host);
                return new
                {
                    host.Offered, host.Delivered,
                    blocked = catalog.Blocked.Concat(primary.Blocked).Concat(additional.Blocked).ToArray()
                };
            default: throw new ArgumentException("Unknown profile test.");
        }
    }

    public static int Run(string path, string mode, string? password)
    {
        if (mode == "invalid")
        {
            using var input = File.OpenRead(path);
            try
            {
                using var rejected = PdfDocument.Open(input, password, (Pdf20ReadingPolicy)1024);
                return 2;
            }
            catch (ArgumentOutOfRangeException) { if (input.Position != 0) return 2; }
            using var source = PdfDocument.Open(input, password);
            using var output = new MemoryStream();
            try
            {
                source.WriteCheckedIncrementalCopy((Pdf20WritingPolicy)1024, output, new(), password);
                return 2;
            }
            catch (ArgumentOutOfRangeException)
            {
                Console.WriteLine(JsonSerializer.Serialize(new { output.Length }));
                return 0;
            }
        }
        var specific = mode switch
        {
            "info" or "file-collection" => Pdf20ReadingPolicy.IgnoreLegacyDocumentInfo,
            "bounds" => Pdf20ReadingPolicy.IgnoreLegacyPagePreferences,
            "paint" or "screen" => Pdf20ReadingPolicy.IgnoreLegacyTransferFunctions,
            "targets" => Pdf20ReadingPolicy.IgnorePlatformActionTargets,
            "file-recipient" or "file-attachment" or "file-stream" or "file-lexicon" or "file-screen" =>
                Pdf20ReadingPolicy.IgnorePlatformFileData,
            "traps" or "plates" or "opi" or "file-reference" => Pdf20ReadingPolicy.IgnoreLegacyPrepress,
            _ => throw new ArgumentException("Unknown profile.")
        };
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            ordinary = Read(path, password, mode, Pdf20ReadingPolicy.Compatibility),
            selected = Read(path, password, mode, specific),
            unrelated = Read(path, password, mode, Pdf20ReadingPolicy.IgnoreLegacyFormsAndMedia),
            combined = Read(path, password, mode, Pdf20ReadingPolicy.IgnoreSelectedDeprecations)
        }));
        return 0;
    }
}
