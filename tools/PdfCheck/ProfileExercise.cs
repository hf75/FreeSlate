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
        if (mode == "file-external")
        {
            int calls = 0;
            var bytes = PdfExternalStream.FromProvider(4, 0, () =>
            {
                calls++;
                return "0 1 0 rg 0 0 120 90 re f"u8.ToArray();
            });
            using var supplied = PdfDocument.OpenWithExternalStreams(input, [bytes], policy, password);
            if (!supplied.AccessRights.CanCopy) throw new UnauthorizedAccessException("Extraction prohibited.");
            return new { pixels = Sample(supplied.Scene(1)), calls };
        }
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

    static object Handlers(PdfDocument doc)
    {
        static int[] Painted(PageScene scene)
        {
            if (scene.Width != 120 || scene.Height != 90) throw new InvalidDataException("Expected grid.");
            using var bitmap = SKBitmap.Decode(SkiaScene.Png(scene, .75, 120, 90));
            return Enumerable.Range(0, 30).Where(i => bitmap.GetPixel(i*4+2, 45) is
                { Red: < 30, Green: > 220, Blue: < 30 }).ToArray();
        }
        return new
        {
            view = Painted(doc.Scene(1)),
            print = Painted(doc.ReadPreferredPage(1, true).Scene),
            hits = doc.AnnotationAreas(1).Select(a => a.Subtype).ToArray()
        };
    }

    static object Opening(PdfDocument doc)
    {
        int page = doc.ApplyLocalDocumentAction("OpenAction").Destination?.Page ?? 1;
        var steps = doc.OpeningFragment("#zoom=175&comment=note&page=1&zoom=125&fdf=data.fdf", page);
        using var data = new MemoryStream();
        doc.WriteFdf(data);
        var applied = doc.ApplyOpeningFragment("#view=FitH,12&fdf=data.fdf&zoom=160", page,
            [new("data.fdf", data.ToArray())]);
        bool invalid = false, missing = false, cancelled = false;
        try { doc.OpeningFragment("zoom=0", page); }
        catch (FormatException) { invalid = true; }
        try { doc.ApplyOpeningFragment("zoom=135&fdf=missing.fdf", page, []); }
        catch (InvalidDataException) { missing = true; }
        try { doc.OpeningFragment("zoom=175", page, new CancellationToken(true)); }
        catch (OperationCanceledException) { cancelled = true; }
        object[] Describe(IReadOnlyList<PdfFragmentStep> list) => list.Select(s => (object)new
            { s.Parameter, s.Resolved, page = s.Target?.Page, zoom = s.Target?.Zoom }).ToArray();
        return new { page, steps = Describe(steps), applied = Describe(applied), invalid, missing, cancelled };
    }

    // The test document is synthetic. Observe whether a caller ever receives
    // an active document and whether an external callback is reached.
    static object Preflight(string path, string? password, string mode, bool strict)
    {
        using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: >0 } cert
            ? X509Certificate2.CreateFromPemFile(cert, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
        using var input = File.OpenRead(path);
        using var output = new MemoryStream();
        var policy = strict ? Pdf20ReadingPolicy.RejectKnownDeprecations : Pdf20ReadingPolicy.Compatibility;
        var token = new CancellationToken(mode == "strict-cancel");
        bool opened = false;
        int calls = 0;
        try
        {
            PdfDocument OpenInput()
            {
                if (mode == "strict-file") return PdfDocument.Open(path, password, policy, token);
                if (mode is "strict-volatile" or "strict-write" or "strict-fixed" or "strict-program")
                {
                    ReadOnlyMemory<byte> green = "0 1 0 rg 0 0 120 90 re f"u8.ToArray();
                    var supplied = mode switch
                    {
                        "strict-fixed" => new PdfExternalStream(4, 0, green),
                        "strict-program" => new PdfExternalStream(4, 0, "0 1 0 rg 0 0 120 90 re F"u8.ToArray()),
                        _ => PdfExternalStream.FromProvider(4, 0, () => { calls++; return green; })
                    };
                    return PdfDocument.OpenWithExternalStreams(input, [supplied],
                        mode == "strict-write" ? Pdf20ReadingPolicy.Compatibility : policy, password, recipient, token);
                }
                if (mode == "strict-differences")
                {
                    using var data = PdfDocument.Open(input);
                    using var first = data.OpenRevisionStream(1);
                    return PdfDocument.Open(first, password, policy);
                }
                return recipient == null ? PdfDocument.Open(input, password, policy, token) :
                    PdfDocument.OpenWithCertificate(input, recipient, policy, token);
            }
            using var doc = OpenInput();
            opened = true;
            if (mode == "strict-write")
            {
                var report = doc.WriteCheckedIncrementalCopy(strict ? Pdf20WritingPolicy.RejectKnownDeprecations :
                    Pdf20WritingPolicy.Compatibility, output, new(), password, recipient);
                return new { status = report.Outcome, calls, output.Length };
            }
            object Render(PdfDocument current)
            {
                if (!current.AccessRights.CanCopy) throw new UnauthorizedAccessException("Extraction prohibited.");
                return new { status = "read", current.Version, pixels = Sample(current.Scene(1)),
                    text = current.Text(1).Length, calls };
            }
            if (mode == "strict-differences")
            {
                using var offset = doc.OpenSourceStream();
                input.Position = offset.Length;
                using var delta = new MemoryStream();
                delta.Write("%FDF-1.2\n1 0 obj\n<< /FDF << /Differences 2 0 R >> >>\nendobj\n"u8);
                delta.Write(System.Text.Encoding.ASCII.GetBytes(FormattableString.Invariant(
                    $"2 0 obj\n<< /Length {input.Length-input.Position} >>\nstream\n")));
                input.CopyTo(delta);
                delta.Write("\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n"u8);
                delta.Position = 0;
                using var next = doc.OpenFdfDifferences(PdfFdfDocument.Open(delta));
                return Render(next);
            }
            if (mode is "strict-member" or "strict-history")
            {
                using var nested = mode == "strict-member" ? doc.OpenCollectionItem(0) : doc.OpenRevision(1);
                return Render(nested);
            }
            return Render(doc);
        }
        catch (Exception ex) when (ex is InvalidDataException or OperationCanceledException or
            NotSupportedException or UnauthorizedAccessException or ArgumentException)
        {
            return new
            {
                status = ex.GetType().Name, opened, calls, input.Position, output.Length,
                retired = ex.Message.Contains("deprecated feature", StringComparison.Ordinal)
            };
        }
    }

    public static int Run(string path, string mode, string? password)
    {
        if (mode is "strict" or "strict-file" or "strict-history" or "strict-member" or
            "strict-cancel" or "strict-volatile" or "strict-fixed" or "strict-program" or "strict-write" or "strict-differences")
        {
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                ordinary = Preflight(path, password, mode, false),
                strict = Preflight(path, password, mode, true)
            }));
            return 0;
        }
        if (mode == "output")
        {
            var data = File.ReadAllBytes(path);
            object Check(Pdf20WritingPolicy policy, bool cancel = false)
            {
                using var output = new MemoryStream();
                try
                {
                    var report = PdfDocument.WriteCheckedOutput(policy, output, data, password,
                        cancellationToken: new CancellationToken(cancel));
                    return new { status = report.Outcome, output.Length, same = data.AsSpan().SequenceEqual(output.ToArray()) };
                }
                catch (Exception ex) when (ex is InvalidDataException or OperationCanceledException or
                    NotSupportedException or UnauthorizedAccessException or ArgumentException)
                {
                    return new { status = ex.GetType().Name, output.Length };
                }
            }
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                ordinary = Check(Pdf20WritingPolicy.Compatibility),
                strict = Check(Pdf20WritingPolicy.RejectKnownDeprecations),
                cancelled = Check(Pdf20WritingPolicy.RejectKnownDeprecations, true)
            }));
            return 0;
        }
        if (mode is "opening" or "handlers" or "fdf-code")
        {
            using var source = PdfDocument.Open(path, password);
            if (!source.AccessRights.CanCopy) throw new UnauthorizedAccessException("Extraction prohibited.");
            object response = mode switch
            {
                "opening" => Opening(source),
                "handlers" => Handlers(source),
                _ => Convert.ToHexString(PdfFdfDocument.MacFileTypeCode)
            };
            Console.WriteLine(JsonSerializer.Serialize(response));
            return 0;
        }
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
            "file-external" or "file-recipient" or "file-attachment" or "file-stream" or "file-lexicon" or "file-screen" =>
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
