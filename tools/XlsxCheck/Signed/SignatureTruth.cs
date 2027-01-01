using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using FreeSlate.Opc;
using XlsxCheck.Excel;

namespace XlsxCheck.Signed;

/// <summary>
/// Asks Excel what it says of signed workbooks (<see cref="SignatureCases"/>) through Workbook.Signatures; the answers stay in
/// questions/signatures.tsv, one line for each signature: the case, the verdicts on the content and on the certificate, who
/// signed, who gave the certificate, the text and the comment.
/// </summary>
sealed class SignatureTruth : ICheckCommand
{
    public string Name => "signatures-truth";

    public string Help => "asks Excel what it says of signed workbooks (needs Excel)";

    public static string PathOf => System.IO.Path.Combine(Repo.Corpus, "questions", "signatures.tsv");

    // ContentVerificationResults and CertificateVerificationResults of Office's object model.
    static readonly string[] Contents = ["error", "verifying", "unverified", "valid", "modified"];
    static readonly string[] Certificates = ["error", "verifying", "unverified", "valid", "invalid", "expired", "revoked", "untrusted"];

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows())
            return 1;
        return words is ["files", { } where] ? Files(where, options.Contains("--verbose")) : words is ["kinds"] ? Kinds() : words is ["links"] ? Links(options.Contains("--verbose")) : words is ["projects", ..] ? Projects(words.Count > 1 ? int.Parse(words[1], CultureInfo.InvariantCulture) : 200) : Ask(words, options.Contains("--verbose"));
    }

    /// <summary>
    /// Signs workbooks of the projects, spread over all of them, and holds what the engine says of each against what Excel
    /// says: how both go through real files, whose parts and relationships are of every kind. Nothing is kept but the count.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static int Projects(int count)
    {
        var all = Repo.Workbooks().Where(n => n.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            && !new[] { "fuzz", "crash", "cve", "exploit", "poc", "password", "encrypt" }.Any(w => Path.GetFileName(n).Contains(w, StringComparison.OrdinalIgnoreCase)) && new FileInfo(Repo.File(n)).Length < 300_000).ToList();
        var signed = new Queue<(string Name, byte[] File, string Ours)>();
        for (var i = 0; i < count && all.Count > 0; i++)
        {
            var name = all[(int)((long)i * all.Count / count)];
            try
            {
                var file = SigningKit.Sign(File.ReadAllBytes(Repo.File(name)), new Signing { Signer = SignatureCases.Ann });
                using var package = OpcPackage.Open(file);
                signed.Enqueue((name, file, PackageSignatures.Read(package, null)[0] is var signature && signature.Holds ? "valid" : signature.Findings.Any(f => f.EndsWith("is not signed.", StringComparison.Ordinal)) ? "error" : "modified"));
            }
            catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException or PasswordException or ArgumentException or NotSupportedException or KeyNotFoundException)
            {
            }
        }
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-signed-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "Signed.xlsx");
        var (same, other, unopened) = (0, 0, 0);
        while (signed.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            ExcelSession? excel = null;
            var clock = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                while (clock.Elapsed < TimeSpan.FromSeconds(140) && signed.TryDequeue(out var next))
                {
                    File.WriteAllBytes(path, next.File);
                    var said = Verdict(ref excel, path);
                    if (said == null)
                        unopened++;
                    else if (said == next.Ours)
                        same++;
                    else
                    {
                        other++;
                        Console.WriteLine($"  {next.Name}: Excel {said}, the engine {next.Ours}");
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        Console.WriteLine($"{same} signed workbooks judged as Excel judges them, {other} otherwise; {unopened} Excel does not open");
        return other;
    }

    /// <summary>What Excel says of the content of a file's first signature; null for a file it does not open.</summary>
    [SupportedOSPlatform("windows")]
    static string? Verdict(ref ExcelSession? excel, string path)
    {
        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
        var session = excel;
        try
        {
            return session.Step(() =>
            {
                dynamic book = session.Open(path);
                try { return Contents[(int)book.Signatures.Item(1).Details.ContentVerificationResults]; }
                finally { ExcelSession.Close(book); }
            });
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidOperationException)
        {
            try
            {
                if (session.Broken)
                    excel = null;
                else
                    session.CloseAll();
            }
            catch (COMException) { excel = null; }
            return null;
        }
    }

    /// <summary>Asks Excel about the workbooks of a folder, whoever signed them; the answers stand beside it in a file of its name.</summary>
    [SupportedOSPlatform("windows")]
    static int Files(string folder, bool verbose)
    {
        var waiting = new Queue<string>(Directory.EnumerateFiles(folder).Order(StringComparer.Ordinal));
        var lines = new List<string>();
        while (waiting.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            ExcelSession? excel = null;
            var clock = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                while (clock.Elapsed < TimeSpan.FromSeconds(140) && waiting.TryDequeue(out var path))
                    lines.AddRange(Asked(ref excel, Path.GetFileName(path), path, verbose));
                if (waiting.Count == 0)
                    lines.Add($"# Excel {excel?.Version}");
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        File.WriteAllLines(Path.TrimEndingDirectorySeparator(folder) + ".tsv", lines, new UTF8Encoding(false));
        Console.WriteLine($"{lines.Count} answers");
        return 0;
    }

    /// <summary>The lines Excel gives a file, or one that says why it does not open it.</summary>
    [SupportedOSPlatform("windows")]
    static List<string> Asked(ref ExcelSession? excel, string name, string path, bool verbose)
    {
        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
        var session = excel;
        try
        {
            return session.Step(() => Read(session, name, path, verbose));
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidOperationException or IOException)
        {
            try
            {
                if (session.Broken)
                    excel = null;
                else
                    session.CloseAll();
            }
            catch (COMException)
            {
                // Excel is gone: the next question starts another one.
                excel = null;
            }
            return [$"{name}\tnot opened\t{e.Message.ReplaceLineEndings(" ")}"];
        }
    }

    public static string KindsPath => System.IO.Path.Combine(Repo.Corpus, "questions", "signatures-kinds.tsv");

    /// <summary>The types of relationships asked about, each with the kind of part it led to, whether that was outside the file, and Office's verdict.</summary>
    public static IEnumerable<(string Type, string Kind, bool External, string Verdict)> KindsAnswered() =>
        File.ReadLines(KindsPath).Where(l => l.Length > 0 && l[0] != '#').Select(l => l.Split('\t')).Select(f => (f[0], f[1], f[2] == "outside", f[3]));

    /// <summary>
    /// The kinds of parts by the letters they are written in: whether a signature holds that writes one so while the file writes it in other letters, and, where that is
    /// none, whether one does where the file writes it so as well. A kind Office knows has one spelling, one it does not know that of the file.
    /// </summary>
    public static IEnumerable<(string Kind, string Alone, string Both)> LettersAnswered() =>
        File.ReadLines(Path.Combine(Repo.Corpus, "questions", "signatures-letters.tsv")).Where(l => l.Length > 0 && l[0] != '#').Select(l => l.Split('\t')).Select(f => (f[0], f[1], f.ElementAtOrDefault(2) ?? ""));

    /// <summary>
    /// Asks Excel again which relationships may be put into a signed workbook. What stands there was answered by Word, PowerPoint
    /// and Excel, which agreed about every type; one that keeps Excel from opening the workbook stays as it is.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static int Kinds()
    {
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-kinds-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var asked = KindsAnswered().ToList();
        for (var i = 0; i < asked.Count; i++)
            File.WriteAllBytes(Path.Combine(folder, $"{i:0000}.xlsx"), SignatureCases.Linked(asked[i].Type, asked[i].Kind, asked[i].External));
        Files(folder, false);
        var said = File.ReadLines(folder + ".tsv").Where(l => l[0] != '#').Select(l => l.Split('\t')).ToDictionary(f => int.Parse(f[0][..4], CultureInfo.InvariantCulture), f => f[1]);
        var lines = asked.Select((a, i) => $"{a.Type}\t{a.Kind}\t{(a.External ? "outside" : "part")}\t{(said.GetValueOrDefault(i) is "valid" or "error" ? said[i] : a.Verdict)}").ToList();
        for (var i = 0; i < asked.Count; i++)
        {
            if (said.GetValueOrDefault(i) != asked[i].Verdict)
                Console.WriteLine($"  {asked[i].Type} {asked[i].Kind}: {asked[i].Verdict} was said, now {said.GetValueOrDefault(i)}");
        }
        File.WriteAllLines(KindsPath, [.. File.ReadLines(KindsPath).Where(l => l.StartsWith('#')), .. lines], new UTF8Encoding(false));
        try { Directory.Delete(folder, true); File.Delete(folder + ".tsv"); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        return 0;
    }

    public static string LinksPath => System.IO.Path.Combine(Repo.Corpus, "questions", "signatures-links.tsv");

    /// <summary>The folder a part stands in, without its number: what a relationship starts from.</summary>
    static string From(string part) => part == "/" ? "file" : part.Split('/')[^2];

    /// <summary>
    /// Which relationships Excel wants signed: of each kind there is one in some workbook of the projects; the smallest that
    /// Excel calls valid when it is signed whole is signed once more without that relationship and what it names. Kept are
    /// the kind and the verdicts, nothing of the workbooks.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static int Links(bool verbose)
    {
        var chosen = new SortedDictionary<(string Type, string From), SortedSet<(long Size, string File)>>();
        foreach (var name in Repo.Workbooks().Where(n => n.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)))
        {
            var info = new FileInfo(Repo.File(name));
            if (info.Length > 1_000_000 || new[] { "fuzz", "crash", "cve", "exploit", "poc", "password", "encrypt" }.Any(w => info.Name.Contains(w, StringComparison.OrdinalIgnoreCase)))
                continue;
            try
            {
                using var package = OpcPackage.Open(File.ReadAllBytes(info.FullName));
                foreach (var part in package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
                {
                    var source = OpcPackage.SourcePart(part);
                    foreach (var link in package.Relationships(source))
                    {
                        if (!chosen.TryGetValue((link.Type, From(source)), out var files))
                            chosen[(link.Type, From(source))] = files = [];
                        files.Add((info.Length, info.FullName));
                        if (files.Count > 6)
                            files.Remove(files.Max);
                    }
                }
            }
            catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException or PasswordException or ArgumentException or NotSupportedException or KeyNotFoundException)
            {
            }
        }
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-links-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var lines = new List<string>();
        var waiting = new Queue<(string Type, string From)>(chosen.Keys);
        var version = "";
        while (waiting.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            ExcelSession? excel = null;
            var clock = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                while (clock.Elapsed < TimeSpan.FromSeconds(140) && waiting.TryDequeue(out var kind))
                {
                    var (whole, without) = ("", "");
                    foreach (var (_, file) in chosen[kind])
                    {
                        try
                        {
                            var bytes = File.ReadAllBytes(file);
                            var how = new Signing { Signer = SignatureCases.Ann };
                            whole = Said(SigningKit.Sign(bytes, how));
                            if (verbose)
                                Console.WriteLine($"  {whole} {Path.GetFileName(file)}");
                            if (whole != "valid")
                                continue;
                            var gone = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            using (var package = OpcPackage.Open(bytes))
                            {
                                foreach (var part in package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && From(OpcPackage.SourcePart(n)) == kind.From))
                                    gone.UnionWith(package.Relationships(OpcPackage.SourcePart(part)).Where(r => r.Type == kind.Type && !r.External).Select(r => r.Target));
                            }
                            without = Said(SigningKit.Sign(bytes, how with { Signs = n => !gone.Contains(n), SignsLink = (n, r) => !(r.Type == kind.Type && From(OpcPackage.SourcePart(n)) == kind.From) }));
                            break;
                        }
                        catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException or KeyNotFoundException or ArgumentException)
                        {
                            whole = "not signed";
                        }
                    }
                    lines.Add($"{kind.Type}\t{kind.From}\t{whole}\t{without}".TrimEnd());
                    Console.WriteLine(lines[^1]);

                    string Said(byte[] signed)
                    {
                        var path = Path.Combine(folder, "Signed.xlsx");
                        File.WriteAllBytes(path, signed);
                        var said = Verdict(ref excel, path) ?? "not opened";
                        version = excel == null ? version : "Excel " + excel.Version;
                        return said;
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        File.WriteAllLines(LinksPath, ["# " + version, .. lines.Order(StringComparer.Ordinal)], new UTF8Encoding(false));
        return 0;
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> words, bool verbose)
    {
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-signed-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var cases = SignatureCases.All.Concat(SignatureCases.Lenient).Where(c => words.Count == 0 || words.Contains(c.Name)).Select(c => (c.Name, File: c.File())).ToList();
        var lines = new List<string>();
        using var turn = new ExcelTurn();
        turn.WaitOne();
        ExcelSession? excel = null;
        try
        {
            foreach (var (name, file) in cases)
            {
                var path = Path.Combine(folder, name + ".xlsx");
                File.WriteAllBytes(path, file);
                lines.AddRange(Asked(ref excel, name, path, verbose));
            }
            if (words.Count == 0)
                File.WriteAllLines(PathOf, [$"# Excel {excel?.Version}", .. lines], new UTF8Encoding(false));
        }
        finally
        {
            excel?.Dispose();
            turn.Release();
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        foreach (var line in lines)
            Console.WriteLine(line);
        return 0;
    }

    [SupportedOSPlatform("windows")]
    static List<string> Read(ExcelSession excel, string name, string path, bool verbose)
    {
        var lines = new List<string>();
        dynamic book = excel.Open(path, template: Path.GetExtension(path).ToLowerInvariant() is ".xltx" or ".xltm");
        try
        {
            dynamic signatures = book.Signatures;
            int count = signatures.Count;
            if (count == 0)
                lines.Add($"{name}\tunsigned");
            for (var i = 1; i <= count; i++)
            {
                dynamic signature = signatures.Item(i);
                dynamic details = signature.Details;
                int content = details.ContentVerificationResults, certificate = details.CertificateVerificationResults;
                for (var tries = 0; tries < 50 && (content == 1 || certificate == 1); tries++)
                {
                    Thread.Sleep(100);
                    (content, certificate) = (details.ContentVerificationResults, details.CertificateVerificationResults);
                }
                lines.Add(string.Join('\t', name, Contents[content], Certificates[certificate], Get(() => signature.Signer), Get(() => signature.Issuer), Get(() => details.SignatureText), Get(() => details.SignatureComment),
                    Flag("valid", () => signature.IsValid) + Flag("expired", () => details.IsCertificateExpired) + Flag("untrusted", () => details.IsCertificateUntrusted) + Flag("revoked", () => details.IsCertificateRevoked)
                    + Flag("signed", () => details.IsSigned) + Flag("line", () => signature.IsSignatureLine),
                    Get(() => signature.IsSignatureLine) == "True" ? $"{Get(() => signature.Setup.Id)}|{Get(() => signature.Setup.SuggestedSigner)}|{Get(() => signature.Setup.SuggestedSignerLine2)}|{Get(() => signature.Setup.SuggestedSignerEmail)}|{Get(() => signature.Setup.SigningInstructions)}|{Get(() => signature.Setup.AllowComments)}|{Get(() => signature.Setup.ShowSignDate)}" : "").TrimEnd());
                // GetCertificateDetail is not asked: Excel 16 ends over it.
                if (verbose)
                    lines.Add($"  signed on {Get(() => signature.SignDate)}, expires {Get(() => signature.ExpireDate)}, provider {Get(() => details.SignatureProvider)}");
            }
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return lines;

        static string Get(Func<object?> ask)
        {
            try { return (Convert.ToString(ask(), CultureInfo.InvariantCulture) ?? "").Replace('\t', ' ').ReplaceLineEndings(" "); }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or ArgumentException or NotImplementedException) { return ""; }
        }

        static string Flag(string word, Func<object?> ask) => Get(ask) == "True" ? word + " " : "";
    }
}
