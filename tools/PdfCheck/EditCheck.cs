using System.Globalization;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

// Complete copies and editing sessions, driven by a JSON request.
internal static class EditCheck
{
    static readonly JsonSerializerOptions Json = new()
    {
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow, AllowDuplicateProperties = false,
        Converters = { new JsonStringEnumConverter(allowIntegerValues:false),new Language() }
    };

    sealed class Language : JsonConverter<CultureInfo>
    {
        public override CultureInfo Read(ref Utf8JsonReader reader,Type type,JsonSerializerOptions options) => CultureInfo.GetCultureInfo(reader.GetString()!);
        public override void Write(Utf8JsonWriter writer,CultureInfo value,JsonSerializerOptions options) => writer.WriteStringValue(value.Name);
    }

    internal sealed record Output(string? Password = null,bool Unprotected = false,string? Owner = null,string? Open = null,
        string? Single = null,string[]? Permissions = null,bool Aes128 = false,string[]? Recipients = null,string? Version = null,
        bool? CompressObjects = null,bool CompressStreams = false,bool MergeDuplicates = false,bool Smallest = false,
        bool DiscardSignatures = false)
    {
        internal PdfSaveOptions Options()
        {
            var granted = PdfCopyPermissions.None;
            foreach (var name in Permissions ?? ["All"]) granted |= Enum.Parse<PdfCopyPermissions>(name);
            return new()
            {
                Protection = Unprotected ? PdfProtection.None : Single != null ? PdfProtection.Password(Single,Aes128) :
                    Owner != null ? PdfProtection.Passwords(Owner,Open ?? "",granted,Aes128) :
                    Recipients != null ? PdfProtection.Recipients([..Recipients.Select(p =>
                        new PdfRecipientAccess(X509CertificateLoader.LoadCertificateFromFile(p),PdfCopyPermissions.All,true))]) : null,
                Version = Version, CompressObjects = Smallest ? true : CompressObjects, CompressStreams = Smallest || CompressStreams,
                MergeDuplicates = Smallest || MergeDuplicates, DiscardSignatures = DiscardSignatures
            };
        }
    }

    internal static T Request<T>(string path) => JsonSerializer.Deserialize<T>(File.ReadAllBytes(path),Json) ??
        throw new InvalidDataException("Expected a request.");

    internal static int Publish(MemoryStream data,string output,CheckSession.Payload? probe)
    {
        if (probe != null)
        {
            if (data.Length > 16*1024*1024) return int.MinValue;
            probe.Revision = data.ToArray();
            return 0;
        }
        using var target = File.Open(output,FileMode.CreateNew,FileAccess.Write);
        data.WriteTo(target);
        return 0;
    }

    // Many documents at once, for comparing text and pictures before and after.
    // Each line of the list is a source and the name of its result.
    internal static int Each(string list,string directory,string? request)
    {
        var wanted = request == null ? new Output() : Request<Output>(request);
        var jobs = File.ReadAllLines(list).Select(l => l.Split('\t')).ToArray();
        var gate = new Lock();
        Parallel.ForEach(jobs,new ParallelOptions { MaxDegreeOfParallelism = Math.Min(12,Environment.ProcessorCount) },job =>
        {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            string? error = null;
            long before = new FileInfo(job[0]).Length,after = 0;
            try
            {
                using var pdf = PdfDocument.Open(job[0],wanted.Password);
                using var data = new MemoryStream();
                pdf.WriteFullCopy(data,wanted.Options());
                after = data.Length;
                File.WriteAllBytes(Path.Combine(directory,job[1]),data.ToArray());
            }
            catch (Exception ex) { error = $"{ex.GetType().Name}: {ex.Message}"; }
            string line = JsonSerializer.Serialize(new { Source = job[0],Name = job[1],before,after,error,ms = clock.ElapsedMilliseconds });
            lock (gate) Console.WriteLine(line);
        });
        return 0;
    }

    static PdfDocument OpenSource(string path,string? password)
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is not { Length:>0 } certificate)
            return PdfDocument.Open(path,password ?? Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"));
        using var recipient = X509Certificate2.CreateFromPemFile(certificate,Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM"));
        return PdfDocument.OpenWithCertificate(path,recipient);
    }

    internal static bool Throws<T>(Action action) where T:Exception
    {
        try { action(); }
        catch (T) { return true; }
        return false;
    }

    internal static int CopyContract(string source)
    {
        var checks = new Dictionary<string,bool>();
        byte[] original = File.ReadAllBytes(source);
        string own = source+".own.pdf";
        File.WriteAllBytes(own,original);
        using (var pdf = PdfDocument.Open(own))
        {
            using var used = new MemoryStream([1],0,1,true);
            checks["filled"] = Throws<ArgumentException>(() => pdf.WriteFullCopy(used));
            using var closed = new MemoryStream(new byte[9],writable:false);
            checks["readonly"] = Throws<ArgumentException>(() => pdf.WriteFullCopy(closed));
            using var target = new MemoryStream();
            checks["cancelled"] = Throws<OperationCanceledException>(() => pdf.WriteFullCopy(target,null,new CancellationToken(true)));
            checks["refused"] = Throws<ArgumentException>(() => pdf.WriteFullCopy(target,new() { Version = "1.0" }));
            checks["empty"] = target.Length == 0;
            pdf.WriteFullCopy(target);
            checks["open"] = target.CanWrite && target.Length > 0;
            // The same document gives the same bytes, also over its own file.
            pdf.WriteFullCopy(own);
            checks["same"] = File.ReadAllBytes(own).AsSpan().SequenceEqual(target.ToArray());
            checks["alone"] = Directory.GetFiles(Path.GetDirectoryName(own)!,"*.tmp").Length == 0;
            string missing = Path.Combine(source+".none","x.pdf");
            checks["folder"] = Throws<DirectoryNotFoundException>(() => pdf.WriteFullCopy(missing));
            pdf.Dispose();
            checks["disposed"] = Throws<ObjectDisposedException>(() => pdf.WriteFullCopy(new MemoryStream()));
        }
        checks["hidden"] = !PdfProtection.Passwords("visible","secret",PdfCopyPermissions.All).ToString()!.Contains("secret");
        checks["source"] = File.ReadAllBytes(source).AsSpan().SequenceEqual(original);
        Console.WriteLine(JsonSerializer.Serialize(checks));
        return 0;
    }

    // What a program can rely on, whatever the document says. The source has one page.
    internal static int EditContract(string source)
    {
        var checks = new Dictionary<string,bool>();
        byte[] original = File.ReadAllBytes(source);
        string own = source+".own.pdf";
        File.WriteAllBytes(own,original);
        var session = PdfEditSession.Open(own);
        using (session)
        {
            // The file is read once and not kept open.
            File.Delete(own);
            var first = session.Document;
            checks["begin"] = !session.Changed && !session.CanUndo && !session.CanRedo && !session.Undo() && !session.Redo() && session.Steps.Count == 0;
            session.InsertBlankPage(2,200,300);
            checks["step"] = session.Changed && session.PageCount == 2 && session.Steps is ["Insert page"] && !ReferenceEquals(first,session.Document);
            checks["old document"] = Throws<ObjectDisposedException>(() => first.WriteFullCopy(new MemoryStream()));
            session.CancellationToken = new(true);
            var kept = session.Document;
            checks["cancelled"] = Throws<OperationCanceledException>(() => session.DeletePages(1));
            session.CancellationToken = default;
            checks["no page"] = Throws<ArgumentOutOfRangeException>(() => session.DeletePages(3)) && Throws<ArgumentOutOfRangeException>(() => session.DeletePages(0));
            checks["twice"] = Throws<ArgumentException>(() => session.DeletePages(1,1));
            checks["all"] = Throws<InvalidOperationException>(() => session.DeletePages(1,2));
            checks["places"] = Throws<ArgumentOutOfRangeException>(() => session.MovePages([1],3)) && Throws<ArgumentOutOfRangeException>(() => session.InsertBlankPage(4)) &&
                Throws<ArgumentOutOfRangeException>(() => session.InsertBlankPage(1,0,10)) && Throws<ArgumentException>(() => session.ArrangePages([1])) &&
                Throws<ArgumentOutOfRangeException>(() => session.RotatePages([1],45)) && Throws<ArgumentOutOfRangeException>(() => session.LabelPages(2,1,PdfLabelStyle.Decimal));
            checks["untouched"] = ReferenceEquals(kept,session.Document) && session.Steps.Count == 1;
            using var used = new MemoryStream([1],0,1,true);
            checks["filled"] = Throws<ArgumentException>(() => session.Save(used)) && Throws<ArgumentException>(() => session.SaveRevision(used)) && session.Changed;
            checks["folder"] = Throws<DirectoryNotFoundException>(() => session.Save(Path.Combine(source+".none","x.pdf"))) && session.Changed;
            session.Save(own);
            checks["saved"] = !session.Changed && File.Exists(own) && Directory.GetFiles(Path.GetDirectoryName(own)!,"*.tmp").Length == 0;
            checks["undone"] = session.Undo() && session.Changed && session.PageCount == 1 && session.UndoneSteps is ["Insert page"];
            checks["again"] = session.Redo() && !session.Changed && session.PageCount == 2;
            session.Undo();
            session.RotatePages([1],90);
            checks["other way"] = !session.CanRedo && session.Changed && session.Steps is ["Rotate page 1"];
            using (session.Group("Two at once"))
            {
                session.InsertBlankPage(1);
                checks["open group"] = !session.CanUndo && !session.Undo();
                session.InsertBlankPage(1);
            }
            checks["group"] = session.Steps is ["Two at once","Rotate page 1"] && session.PageCount == 3 && session.Undo() && session.PageCount == 1;
            using (session.Group("Nothing")) { }
            checks["empty group"] = session.Steps is ["Rotate page 1"] && session.CanRedo;
            session.Redo();
            session.Limit = 1;
            checks["limit"] = session.Steps is ["Two at once"];
            session.Limit = 0;
            checks["no steps"] = session.Steps.Count == 0 && session.Changed && !session.CanUndo;
            // The session itself can be a source, also for its own pages.
            session.InsertPages(1,session.Document,[1]);
            checks["own pages"] = session.PageCount == 4;
            using (var part = session.ExtractPages([2,1]))
            {
                checks["extract"] = part.PageCount == 2 && part.Changed && !part.CanUndo && session.PageCount == 4;
                session.InsertPages(5,part.Document);
            }
            checks["inserted"] = session.PageCount == 6;
        }
        checks["disposed"] = Throws<ObjectDisposedException>(() => session.DeletePages(1)) && Throws<ObjectDisposedException>(() => _ = session.Document) &&
            Throws<ObjectDisposedException>(() => session.Save(new MemoryStream()));
        session.Dispose();
        using (var created = PdfEditSession.Create(100,200))
        {
            checks["created"] = created.PageCount == 1 && created.Changed && created.Document.PageInfo(1).MediaBox is [0,0,100,200];
            using var output = new MemoryStream();
            created.Save(output);
            checks["stream"] = output.CanWrite && output.Length > 0 && !created.Changed;
            output.Position = 0;
            using var again = PdfEditSession.Open(output);
            checks["read"] = again.PageCount == 1 && output.CanRead;
        }
        using (var both = PdfEditSession.CombineFiles(own,source))
        {
            checks["files"] = both.PageCount == 3 && both.Document.Bookmarks.Select(b => (b.Title,b.Page)).SequenceEqual(
                [(Path.GetFileNameWithoutExtension(own),1),(Path.GetFileNameWithoutExtension(source),3)]);
            // Nothing of it is needed any more.
            File.Delete(own);
        }
        checks["none"] = Throws<InvalidOperationException>(() => PdfEditSession.CombineFiles());
        checks["source"] = File.ReadAllBytes(source).AsSpan().SequenceEqual(original);
        Console.WriteLine(JsonSerializer.Serialize(checks));
        return 0;
    }

    // One change of an editing session. A step that names an exception has to end with it and to leave everything as it was.
    internal sealed record Change(string Do,int[]? Pages = null,int At = 0,int By = 0,double[]? Area = null,double Width = 595.28,
        double Height = 841.89,int First = 0,int Last = 0,PdfLabelStyle Style = PdfLabelStyle.Decimal,string Prefix = "",int Start = 1,
        string? Name = null,Change[]? Steps = null,string? Fails = null,int Times = 1,string? File = null,string? FilePassword = null,
        bool Bookmarks = true,string? Heading = null,bool Comments = true,bool Attachments = true,bool Scripts = true,Part[]? Files = null,string? Split = null,long Most = 0,
        string? Text = null,int Index = -1,int[]? Indices = null,CommentCheck.Note? Comment = null,CommentCheck.Note[]? Several = null,
        LinkCheck.Lead? Link = null,LinkCheck.Lead[]? Links = null,LinkCheck.Mark? Bookmark = null,LinkCheck.Mark[]? Order = null,
        ControlCheck.Box? Field = null,ControlCheck.Box[]? Fields = null,string[]? Names = null,string[]? Values = null,Dictionary<string,string>? Data = null,
        PdfFlattenOptions? Flat = null,PdfWatermark? Watermark = null,PdfPageBackground? Background = null,PdfHeaderFooter? Edges = null,PdfBatesNumbers? Bates = null,
        PdfPageElements Elements = PdfPageElements.All,PdfHiddenData Which = PdfHiddenData.All,
        PdfShrinkOptions? Shrink = null,PdfMetadataEdit? Properties = null,System.Text.Json.Nodes.JsonObject? View = null,PdfAttachedFile[]? Attached = null,
        SettingCheck.Revision? Edit = null,string? To = null,bool Wrap = true,PdfTextLook? Look = null,double[]? From = null,PdfTextFormat? Format = null,
        PdfPictureOptions? Picture = null,byte[]? Image = null,double Turn = 0,double Scale = 1,PdfRecognitionOptions? Recognition = null,ReadingCheck.Word[][]? Lines = null,PdfComparisonOptions? Compare = null,
        Dictionary<int,bool>? Layers = null)
    {
        internal PdfImportOptions Options() => new()
        {
            Bookmarks = Bookmarks, Heading = Heading, Comments = Comments, Attachments = Attachments, Scripts = Scripts
        };
    }

    // One of several documents that are joined.
    internal sealed record Part(string File,string? Password = null,int[]? Pages = null,string? Title = null);

    // The steps begin with the file "Into" if it is given. The other one can then be inserted under the name "*". Pages
    // are compared "Bare", without their annotations, if some of them are new.
    internal sealed record Editing(string? Password = null,Change[]? Steps = null,Output? Save = null,bool Revision = false,int? Limit = null,
        string? Into = null,bool? Bare = null,PdfWordOptions? Word = null,PdfWorkbookOptions? Workbook = null,PdfPresentationOptions? Slides = null,Dictionary<int,bool>? Layers = null);

    // Some steps make a new document. The session it is in replaces the one before.
    static PdfEditSession Apply(PdfEditSession session,Change step)
    {
        switch (step.Do)
        {
            case "extract":
                var part = session.ExtractPages(step.Pages!,step.Options());
                session.Dispose();
                return part;
            case "combine":
                var sources = step.Files!.Select(f => PdfDocument.Open(f.File,f.Password)).ToArray();
                try
                {
                    var joined = PdfEditSession.Combine(step.Files!.Select((f,i) => new PdfPageSource(sources[i],f.Pages,f.Title)).ToArray(),step.Options());
                    session.Dispose();
                    return joined;
                }
                finally { foreach (var source in sources) source.Dispose(); }
            case "insert":
                using (var other = PdfDocument.Open(step.File!,step.FilePassword)) session.InsertPages(step.At,other,step.Pages,step.Options());
                break;
            case "replace":
                using (var other = PdfDocument.Open(step.File!,step.FilePassword)) session.ReplacePages(step.At,other,step.Pages,step.Options());
                break;
            case "duplicate": session.DuplicatePages(step.Pages!,step.At); break;
            case "delete": session.DeletePages(step.Pages!); break;
            case "move": session.MovePages(step.Pages!,step.At); break;
            case "arrange": session.ArrangePages(step.Pages!); break;
            case "rotate": session.RotatePages(step.Pages!,step.By); break;
            case "crop": session.CropPages(step.Pages!,new(step.Area![0],step.Area[1],step.Area[2],step.Area[3])); break;
            case "blank": session.InsertBlankPage(step.At,step.Width,step.Height); break;
            case "label": session.LabelPages(step.First,step.Last,step.Style,step.Prefix,step.Start); break;
            case "unlabel": session.RemovePageLabels(); break;
            case "undo": if (!session.Undo()) throw new InvalidOperationException("Nothing to undo."); break;
            case "redo": if (!session.Redo()) throw new InvalidOperationException("Nothing to do again."); break;
            case "group":
                using (session.Group(step.Name!))
                    foreach (var inner in step.Steps!) Apply(session,inner);
                break;
            case "flatten":
                int flattened = session.Flatten(step.Flat);
                if (step.Most != 0 && flattened != step.Most) throw new InvalidDataException("Flattened "+flattened.ToString(CultureInfo.InvariantCulture)+" fields and comments.");
                break;
            case "watermark": session.AddWatermark(step.Watermark!,step.Pages ?? []); break;
            case "background": session.AddBackground(step.Background!,step.Pages ?? []); break;
            case "edges": session.AddHeaderFooter(step.Edges!,step.Pages ?? []); break;
            case "bates":
                long next = session.AddBatesNumbers(step.Bates!,step.Pages ?? []);
                if (step.Most != 0 && next != step.Most) throw new InvalidDataException("The next number is "+next.ToString(CultureInfo.InvariantCulture)+".");
                break;
            case "plain":
                int removed = session.RemovePageElements(step.Elements,step.Pages ?? []);
                if (step.Most != 0 && removed != step.Most) throw new InvalidDataException("Removed "+removed.ToString(CultureInfo.InvariantCulture)+" elements.");
                break;
            case "shrink": Saved = session.Shrink(step.Shrink); break;
            case "hidden": Hidden = session.FindHiddenData(step.Which); break;
            case "unhide":
                // What is found is what goes, and nothing of it can be found afterwards.
                var there = step.Fails == null ? session.FindHiddenData(step.Which) : [];
                Hidden = session.RemoveHiddenData(step.Which);
                if (!Hidden.SequenceEqual(there)) throw new InvalidDataException("Found something else than what is gone: "+Difference(there,Hidden));
                if (session.FindHiddenData(step.Which) is var rest && rest.Count > step.Most) throw new InvalidDataException("Still there: "+string.Join(" | ",rest.Take(12)));
                break;
            case "split": break;
            case "same": Same(session,step.Text,step.Most == 0 ? int.MaxValue : (int)step.Most); break;
            default:
                if (!CommentCheck.Apply(session,step) && !LinkCheck.Apply(session,step) && !ControlCheck.Apply(session,step) && !SettingCheck.Apply(session,step) &&
                    !ItemCheck.Apply(session,step) && !ReadingCheck.Apply(session,step) && !CompareCheck.Apply(session,step) && !TagCheck.Apply(session,step) && !LayerCheck.Apply(session,step)) throw new InvalidDataException("Unknown step "+step.Do);
                break;
        }
        return session;
    }

    // What the last step that looked for hidden data has found.
    [ThreadStatic] static IReadOnlyList<PdfHiddenItem>? Hidden;
    [ThreadStatic] static long? Saved;

    static string Difference(IReadOnlyList<PdfHiddenItem> found,IReadOnlyList<PdfHiddenItem> gone) =>
        $"{found.Count}/{gone.Count}, only found: {string.Join(" | ",found.Except(gone).Take(6))}, only gone: {string.Join(" | ",gone.Except(found).Take(6))}";

    static object? Findings() => Hidden?.Select(h => new
    {
        Kind = h.Kind.ToString(),h.Page,h.Text,
        Area = h.Area is { } a ? new[] { a.TopLeft.X,a.TopLeft.Y,a.TopRight.X,a.TopRight.Y,a.BottomLeft.X,a.BottomLeft.Y,a.BottomRight.X,a.BottomRight.Y }.Select(v => Math.Round(v,2)) : null
    }).ToArray();

    // Whatever is read can be written again, and nothing is different then.
    static void Same(PdfEditSession session,string? kind,int most)
    {
        var found = new List<string>();
        void Try(string what,Action change)
        {
            var before = session.Document;
            if (most-- <= 0) return;
            try { change(); }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or NotSupportedException or InvalidDataException) { found.Add($"{what} {ex.GetType().Name} {ex.Message}"); }
            if (!ReferenceEquals(before,session.Document)) found.Add(what+" has changed.");
        }
        for (int page = 1; page <= session.PageCount && most > 0; page++)
        {
            if (kind is null or "fields") foreach (var field in session.Document.FormControls(page)) Try($"{page}: field {field.Name}",() => session.ChangeField(field));
            if (kind is null or "links") foreach (var link in session.Document.Links(page)) Try($"{page}: link {link.Target}",() => session.ChangeLink(link));
            if (kind is null or "comments") foreach (var comment in session.Document.Comments(page)) Try($"{page}: comment {comment.GetType().Name}",() => session.ChangeComment(comment));
        }
        if (kind is null or "bookmarks") foreach (var bookmark in session.Document.Bookmarks) Try($"bookmark {bookmark.Title}",() => session.ChangeBookmark(bookmark));
        if (found.Count != 0) throw new InvalidDataException($"{found.Count} of what is there: {string.Join(" | ",found.Take(12))}");
    }

    internal static PdfEditSession Start(string path,string? password)
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is not { Length:>0 } certificate)
            return PdfEditSession.Open(path,password ?? Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"));
        using var recipient = X509Certificate2.CreateFromPemFile(certificate,Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM"));
        return PdfEditSession.OpenWithCertificate(path,recipient);
    }

    internal static PdfEditSession Perform(PdfEditSession session,Editing wanted,List<object> report)
    {
        if (wanted.Limit is int limit) session.Limit = limit;
        foreach (var step in wanted.Steps ?? [])
            for (int i = 0; i < step.Times; i++)
            {
                var before = (session.Document,string.Join('|',session.Steps),string.Join('|',session.UndoneSteps));
                string? error = null;
                (Hidden,Saved,ReadingCheck.Read) = (null,null,null);
                try { session = Apply(session,step); }
                catch (Exception ex) when (ex.GetType().Name == step.Fails)
                {
                    error = ex.Message;
                    if (before != (session.Document,string.Join('|',session.Steps),string.Join('|',session.UndoneSteps)))
                        throw new InvalidDataException("A step that failed has changed something.");
                }
                if (step.Fails != null && error == null) throw new InvalidDataException("Expected "+step.Fails);
                var parts = step.Split switch
                {
                    "pages" => session.SplitByPages((int)step.Most), "bookmarks" => session.SplitByBookmarks((int)step.Most),
                    "size" => session.SplitBySize(step.Most), _ => null
                };
                report.Add(new { session.PageCount,session.Changed,session.Steps,session.UndoneSteps,Error = error,Parts = parts?.Select(p => new { p.First,p.Last,p.Title }),Hidden = Findings(),Saved,ReadingCheck.Read });
            }
        return session;
    }

    // A session with the steps of a request, saved at the end.
    internal static int Edit(string source,string output,string request,CheckSession.Payload? probe)
    {
        var wanted = Request<Editing>(request);
        var report = new List<object>();
        using var session = Perform(Start(source,wanted.Password),wanted,report);
        using var data = new MemoryStream();
        if (wanted.Revision) session.SaveRevision(data);
        else session.Save(data,wanted.Save?.Options());
        if (session.Changed) throw new InvalidDataException("Expected a saved session.");
        Console.WriteLine(JsonSerializer.Serialize(report));
        return Publish(data,output,probe);
    }

    // The same steps for many documents, for comparing what the pages show with what they showed before. A page number
    // counts from the end if it is negative, and one that a document does not have is left out.
    internal static int EditEach(string list,string directory,string request)
    {
        var wanted = Request<Editing>(request);
        var jobs = File.ReadAllLines(list).Select(l => l.Split('\t')).ToArray();
        var gate = new Lock();
        Parallel.ForEach(jobs,new ParallelOptions { MaxDegreeOfParallelism = Math.Min(12,Environment.ProcessorCount) },job =>
        {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            string? error = null;
            long before = new FileInfo(job[0]).Length,after = 0;
            int pages = 0;
            // The page of the source each page came from, or of the file the source was put into as a negative number.
            var order = new List<int>();
            PdfEditSession? session = null;
            (Hidden,Saved) = (null,null);
            try
            {
                session = Start(wanted.Into ?? job[0],wanted.Password);
                pages = session.PageCount;
                order.AddRange(Enumerable.Range(1,pages).Select(n => wanted.Into == null ? n : -n));
                var history = new List<int[]> { order.ToArray() };
                int at = 0;
                foreach (var step in wanted.Steps ?? [])
                {
                    int count = session.PageCount;
                    int available = step.Do is "insert" or "replace" ? CountOf(job[0]) : count;
                    var own = step with
                    {
                        Pages = step.Pages?.Select(n => n < 0 ? available+1+n : n).Where(n => n >= 1 && n <= available).Distinct().ToArray(),
                        At = step.At < 0 ? count+2+step.At : Math.Min(step.At,step.Do is "insert" or "duplicate" or "blank" ? count+1 : count),
                        File = step.File == "*" ? job[0] : step.File, Files = step.Files?.Select(f => f.File == "*" ? f with { File = job[0] } : f).ToArray()
                    };
                    if (step.Do == "arrange") own = own with { Pages = Enumerable.Range(1,count).Reverse().ToArray() };
                    if (step.Do is "delete" && own.Pages!.Length == count) continue;
                    if (step.Do is "move") own = own with { At = Math.Min(own.At,count-own.Pages!.Length+1) };
                    session = Apply(session,own);
                    if (step.Do is "undo" or "redo")
                    {
                        order = history[at += step.Do == "undo" ? -1 : 1].ToList();
                        continue;
                    }
                    if (step.Do == "insert") order.InsertRange(own.At-1,own.Pages ?? Enumerable.Range(1,available));
                    if (step.Do == "replace") for (int i = 0; i < own.Pages!.Length; i++) order[own.At-1+i] = own.Pages[i];
                    if (step.Do == "duplicate") order.InsertRange(own.At-1,own.Pages!.Select(n => order[n-1]).ToArray());
                    if (step.Do == "extract") order = own.Pages!.Select(n => order[n-1]).ToList();
                    if (step.Do == "combine") order = own.Files!.SelectMany(f => f.Pages ?? Enumerable.Range(1,CountOf(f.File))).ToList();
                    if (step.Do == "delete") foreach (int n in own.Pages!.OrderDescending()) order.RemoveAt(n-1);
                    if (step.Do == "arrange") order = own.Pages!.Select(n => order[n-1]).ToList();
                    if (step.Do == "blank") order.Insert(own.At-1,0);
                    if (step.Do == "move")
                    {
                        var moved = own.Pages!.Select(n => order[n-1]).ToArray();
                        foreach (int n in own.Pages!.OrderDescending()) order.RemoveAt(n-1);
                        order.InsertRange(own.At-1,moved);
                    }
                    history.RemoveRange(at+1,history.Count-at-1);
                    history.Add(order.ToArray());
                    at++;
                }
                if (session.PageCount != order.Count) throw new InvalidDataException("Unexpected number of pages.");
                using var data = new MemoryStream();
                if (wanted.Revision) session.SaveRevision(data);
                else session.Save(data,wanted.Save?.Options());
                after = data.Length;
                File.WriteAllBytes(Path.Combine(directory,job[1]),data.ToArray());
            }
            catch (Exception ex) { error = $"{ex.GetType().Name}: {ex.Message}"; }
            finally { session?.Dispose(); }
            // A page that shows another one keeps its own annotations, and new comments lie over what is compared.
            bool bare = wanted.Bare ?? wanted.Steps?.Any(s => s.Do is "replace" or "comment" or "mark" or "suggest" or "field" or "refield" or "fill" or "reset") == true &&
                !wanted.Steps.Any(s => s.Do is "uncomment" or "unfield");
            string line = JsonSerializer.Serialize(new { Source = job[0],Name = job[1],Base = wanted.Into,before,after,error,pages,order,bare,ms = clock.ElapsedMilliseconds,
                hidden = Hidden?.GroupBy(h => h.Kind).ToDictionary(g => g.Key.ToString(),g => g.Count()),saved = Saved });
            lock (gate) Console.WriteLine(line);
        });
        return 0;
    }

    static int CountOf(string path)
    {
        using var pdf = PdfDocument.Open(path);
        return pdf.PageCount;
    }

    internal static int FullCopy(string source,string output,string? request,CheckSession.Payload? probe)
    {
        var wanted = request == null ? new Output() : Request<Output>(request);
        using var pdf = OpenSource(source,wanted.Password);
        using var data = new MemoryStream();
        pdf.WriteFullCopy(data,wanted.Options());
        return Publish(data,output,probe);
    }
}
