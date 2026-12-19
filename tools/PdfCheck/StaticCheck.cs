using System.Security.Cryptography;
using System.Text.Json;
using System.Security.Cryptography.X509Certificates;
using FreeSlate;
using FreeSlate.Skia;

// Batch interface for the independent export audit. Each request is an
// explicit local input and range. No filename comes from a PDF. Only new
// files are created in the caller's scratch directory.
internal static class StaticCheck
{
    internal static int Copy(PdfDocument doc,string output,string[] flags)
    {
        bool navigation = false, protect = false, recipients = false;
        string version = "1.7";
        int[]? pages = null;
        for (int i = 0; i < flags.Length; i++)
            switch (flags[i])
            {
                case "--navigation": navigation = true; break;
                case "--protect" when !protect && !recipients: protect = true; break;
                case "--recipients" when !protect && !recipients: recipients = true; break;
                case "--pdf20": version = "2.0"; break;
                case "--pages" when ++i < flags.Length:
                    pages = flags[i].Split(',').Select(int.Parse).ToArray();
                    break;
                default: return 2;
            }
        using var buffer = new MemoryStream();
        if (recipients)
        {
            if (Console.ReadLine() is not { Length:<=16_777_216 } line) return 2;
            using var json=JsonDocument.Parse(line);
            var entries=json.RootElement;
            if (entries.ValueKind!=JsonValueKind.Array || entries.GetArrayLength() is 0 or >1024) return 2;
            var grants=new List<PdfRecipientAccess>();
            try
            {
                foreach (var item in entries.EnumerateArray())
                {
                    if (item.ValueKind!=JsonValueKind.Object || !item.TryGetProperty("certificate",out var bytes) ||
                        !item.TryGetProperty("permissions",out var rights) ||
                        item.EnumerateObject().Any(p=>p.Name is not ("certificate" or "permissions" or "fullControl")) ||
                        item.EnumerateObject().Select(p=>p.Name).Distinct().Count()!=item.EnumerateObject().Count()) return 2;
                    var permissions=(PdfCopyPermissions)rights.GetInt32();
                    bool full=item.TryGetProperty("fullControl",out var all) && all.GetBoolean();
                    var cert=X509CertificateLoader.LoadCertificate(bytes.GetBytesFromBase64());
                    grants.Add(new PdfRecipientAccess(cert,permissions,full));
                }
                if (version=="1.7" && grants.Any(g=>!g.FullControl))
                    Console.Error.WriteLine("PDF 1.7 recipient rights may be misread as full access. Prefer --pdf20.");
                doc.WriteRecipientStaticCopy(buffer,grants,version,pages,navigation);
            }
            finally { foreach (var grant in grants) grant.Certificate.Dispose(); }
        }
        else if (protect)
        {
            // The testing interface receives secrets on stdin, never in the
            // command line, the generated PDF's metadata or diagnostic output.
            if (Console.ReadLine() is not { Length: <= 131072 } line) return 2;
            using var json = JsonDocument.Parse(line);
            var data = json.RootElement;
            if (data.ValueKind!=JsonValueKind.Object || !data.TryGetProperty("user",out var user) ||
                !data.TryGetProperty("owner",out var owner) || user.ValueKind!=JsonValueKind.String ||
                owner.ValueKind!=JsonValueKind.String || data.EnumerateObject().Any(p=>p.Name is not ("user" or "owner" or "permissions")) ||
                data.EnumerateObject().Select(p=>p.Name).Distinct().Count()!=data.EnumerateObject().Count()) return 2;
            var grants = data.TryGetProperty("permissions",out var rights)
                ? (PdfCopyPermissions)rights.GetInt32() : PdfCopyPermissions.All;
            doc.WriteProtectedStaticCopy(buffer,user.GetString()!,owner.GetString()!,grants,version,pages,navigation);
        }
        else doc.WriteStaticCopy(buffer,version,pages,navigation);
        using var file = File.Open(output,FileMode.CreateNew,FileAccess.Write);
        buffer.WriteTo(file);
        return 0;
    }

    internal static int Metadata(PdfDocument doc,string output,bool modern)
    {
        if (Console.ReadLine() is not { Length: <= 131072 } line) return 2;
        using var json = JsonDocument.Parse(line);
        string? Value(string name) => json.RootElement.TryGetProperty(name,out var s) ? s.GetString() : null;
        DateTime? Date(string name) => json.RootElement.TryGetProperty(name,out var s) ? s.GetDateTime() : null;
        var options = SkiaScene.PdfMetadata();
        options.Title = Value("title");
        options.Author = Value("author");
        options.Subject = Value("subject");
        options.Keywords = Value("keywords");
        options.Creator = Value("creator");
        options.Producer = Value("producer") ?? "FreeSlate";
        options.Creation = Date("creation");
        options.Modified = Date("modified");
        using var data = new MemoryStream();
        SkiaScene.Pdf([doc.Scene(1)],data,metadata:options,pdfVersion:modern ? "2.0" : "1.7");
        using var file = File.Open(output,FileMode.CreateNew,FileAccess.Write);
        data.WriteTo(file);
        return 0;
    }

    internal sealed class NonSeekable : Stream
    {
        readonly MemoryStream data = new();
        public byte[] ToArray() => data.ToArray();
        public override bool CanSeek => false;
        public override bool CanRead => false;
        public override bool CanWrite => data.CanWrite;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override int Read(byte[] buffer,int offset,int count) => throw new NotSupportedException();
        public override long Seek(long offset,SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Flush() => data.Flush();
        public override void Write(byte[] buffer,int offset,int count) => data.Write(buffer,offset,count);
        protected override void Dispose(bool disposing)
        {
            if (disposing) data.Dispose();
            base.Dispose(disposing);
        }
    }

    internal static int Contract(PdfDocument doc, PdfDocument other)
    {
        using var memory = new MemoryStream();
        using var canceled = new CancellationTokenSource();
        IEnumerable<int> Interrupt()
        {
            yield return 1;
            canceled.Cancel();
            yield return 1;
        }
        var result = new Dictionary<string,bool>();
        void Expect<T>(string name,Action operation) where T:Exception
        {
            long length = memory.Length;
            try { operation(); result[name] = false; }
            catch (T) { result[name] = memory.CanWrite && memory.Length == length; }
        }
        Expect<ArgumentException>("Empty",() => doc.WriteStaticCopy(memory,pages:[]));
        Expect<ArgumentException>("Version",() => doc.WriteStaticCopy(memory,"1.8"));
        Expect<ArgumentException>("First",() => doc.WriteStaticCopy(memory,pages:[0]));
        Expect<ArgumentException>("Last",() => doc.WriteStaticCopy(memory,pages:[1,doc.PageCount+1]));
        Expect<ArgumentException>("RepeatTarget",() => doc.WriteStaticCopy(memory,pages:[1,1],includeLocalNavigation:true));
        Expect<ArgumentException>("DifferentDocument",() => SkiaScene.Pdf([doc.Scene(1)],memory,navigation:other));
        Expect<OperationCanceledException>("During",() =>
            doc.WriteStaticCopy(memory,pages:Interrupt(),cancellationToken:canceled.Token));
        Expect<OperationCanceledException>("Before",() => doc.WriteStaticCopy(memory,cancellationToken:canceled.Token));
        using var nonSeek = new NonSeekable();
        doc.WriteStaticCopy(nonSeek,pages:[1]);
        using (var reopened = PdfDocument.Open(new MemoryStream(nonSeek.ToArray(),false)))
            result["NonSeekable"] = nonSeek.CanWrite && reopened.PageCount == 1;
        memory.WriteByte(47);
        Expect<ArgumentException>("NotEmpty",() => doc.WriteStaticCopy(memory));
        result["Unchanged"] = memory.ToArray().SequenceEqual(new byte[] { 47 });
        Console.WriteLine(JsonSerializer.Serialize(result));
        return result.Values.All(x => x) ? 0 : 1;
    }

    internal sealed record Request(string Path, int First, int Last, string Hash);
    internal static int Run(string directory, bool navigation)
    {
        if (!Directory.Exists(directory)) return 2;
        PdfDocument? current = null;
        string? path = null, hash = null;
        try
        {
            while (Console.ReadLine() is { } line)
            {
                if (line.Length > 32768) return 2;
                var request = JsonSerializer.Deserialize<Request>(line);
                if (request == null || request.First < 1 || request.Last < request.First) return 2;
                try
                {
                    if (path != request.Path || hash != request.Hash)
                    {
                        current?.Dispose();
                        current = null;
                        path = hash = null;
                        using var data = File.OpenRead(request.Path);
                        string actual = Convert.ToHexString(SHA256.HashData(data));
                        if (!actual.Equals(request.Hash,StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException("Input hash changed.");
                        data.Position = 0;
                        current = PdfDocument.Open(data);
                        path = request.Path;
                        hash = request.Hash;
                    }
                    var doc = current!;
                    if (!doc.AccessRights.CanCopy) throw new UnauthorizedAccessException("Copy permission denied.");
                    if (request.Last > doc.PageCount) throw new InvalidDataException("Unavailable page range.");
                    var pages = Enumerable.Range(request.First,request.Last-request.First+1);
                    object Copy(string version)
                    {
                        using var data = new MemoryStream();
                        doc.WriteStaticCopy(data,version,pages,navigation);
                        data.Position = 0;
                        var report = PdfDocument.Validate(data);
                        string name = Guid.NewGuid().ToString("N")+".pdf";
                        using var stream = File.Open(Path.Combine(directory,name),FileMode.CreateNew,FileAccess.Write);
                        data.WriteTo(stream);
                        return new
                        {
                            name, version, report.Outcome, report.Completed, report.OmittedIssues, report.PagesExamined,
                            report.ObjectsExamined, report.RevisionCount, report.Recovered, report.HeaderVersion,
                            report.EffectiveVersion, report.ContentOperators, report.DeprecatedFeatures,
                            issues = report.Issues.Take(100).Select(i => new { i.Severity,i.Clause,i.Code,i.ObjectNumber,i.Page }),
                            advice = report.PortabilityAdvice.Select(i => i.Code)
                        };
                    }
                    Console.WriteLine(JsonSerializer.Serialize(new
                    {
                        copies = new[] { Copy("1.7"), Copy("2.0") },
                        sizes = pages.Select(number => { var (w,h) = doc.Size(number); return new[] { w,h }; }), warnings = doc.Warnings.Count
                    }));
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
                    NotSupportedException or InvalidOperationException or ArgumentException or FormatException or
                    ArithmeticException or CryptographicException or IndexOutOfRangeException)
                {
                    Console.WriteLine(JsonSerializer.Serialize(new { error = ex.GetType().Name,
                        limit = ex.Message.Contains("limit",StringComparison.OrdinalIgnoreCase) }));
                }
            }
        }
        finally { current?.Dispose(); }
        return 0;
    }
}
