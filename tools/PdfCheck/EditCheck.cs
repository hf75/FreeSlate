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
        Converters = { new JsonStringEnumConverter(allowIntegerValues:false) }
    };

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

    static T Request<T>(string path) => JsonSerializer.Deserialize<T>(File.ReadAllBytes(path),Json) ??
        throw new InvalidDataException("Expected a request.");

    static int Publish(MemoryStream data,string output,CheckSession.Payload? probe)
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

    static bool Throws<T>(Action action) where T:Exception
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

    internal static int FullCopy(string source,string output,string? request,CheckSession.Payload? probe)
    {
        var wanted = request == null ? new Output() : Request<Output>(request);
        using var pdf = OpenSource(source,wanted.Password);
        using var data = new MemoryStream();
        pdf.WriteFullCopy(data,wanted.Options());
        return Publish(data,output,probe);
    }
}
