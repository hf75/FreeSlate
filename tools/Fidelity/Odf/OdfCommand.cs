using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.Versioning;
using Fidelity.PowerPoint;
using Fidelity.Word;

namespace Fidelity.Odf;

/// <summary>
/// OpenDocument files made and read by Office: `odf make` has PowerPoint and Word save presentations and documents as .odp
/// and .odt (artifacts/odf/made, named "odf/made/…"), `odf back` has them open .odp and .odt files and save them in their
/// own formats (artifacts/odf/back): what Office makes of a file, which the engine's reading is compared with; `odf read`
/// writes what the engine makes of them (artifacts/odf/ours).
/// </summary>
[SupportedOSPlatform("windows")]
static class OdfCommand
{
    const int PpSaveAsOpenDocumentPresentation = 35, PpSaveAsOpenXmlPresentation = 24;
    const int WdFormatOpenDocumentText = 23, WdFormatDocumentDefault = 16;

    public static string Made => Path.Combine(Repo.Root, "artifacts", "odf", "made");
    public static string Back => Path.Combine(Repo.Root, "artifacts", "odf", "back");

    /// <summary>Has Office save each deck or document as OpenDocument; those made already stay unless forced.</summary>
    public static void Make(IEnumerable<string> names, bool force) =>
        Convert(names, name => (Repo.DeckFile(name), Path.Combine(Made, name + (Repo.IsDocument(name) ? ".odt" : ".odp"))), force, toOdf: true);

    /// <summary>Has Office save each OpenDocument file in its own format.</summary>
    public static void Return(IEnumerable<string> names, bool force) =>
        Convert(names, name => (Repo.DeckFile(name), Path.Combine(Back, name["odf/".Length..] + (Repo.IsDocument(name) ? ".docx" : ".pptx"))), force, toOdf: false);

    public static string Ours => Path.Combine(Repo.Root, "artifacts", "odf", "ours");

    /// <summary>What the engine makes of OpenDocument files (artifacts/odf/ours): the package it reads each as, and which it fails to read.</summary>
    public static void Read(IEnumerable<string> names)
    {
        var list = names.ToList();
        var (done, failed, refused, slow) = (0, new ConcurrentBag<(string Name, Exception Error)>(), 0, new ConcurrentBag<(string Name, double Seconds)>());
        var watch = Stopwatch.StartNew();
        Parallel.ForEach(list, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount - 2) }, name =>
        {
            var one = Stopwatch.StartNew();
            var target = Path.Combine(Ours, name["odf/".Length..] + (Repo.IsDocument(name) ? ".docx" : ".pptx"));
            try
            {
                using var package = FreeSlate.Opc.OpcPackage.Open(Repo.DeckFile(name), Repo.DeckPassword(name));
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                using (var file = File.Create(target))
                    package.Save(file);
                Interlocked.Increment(ref done);
            }
            catch (Exception e) when (e is InvalidDataException or FreeSlate.Opc.PasswordException)
            {
                Interlocked.Increment(ref refused);
                Console.WriteLine($"  refused  {name}: {e.Message}");
            }
            catch (Exception e)
            {
                failed.Add((name, e));
            }
            slow.Add((name, one.Elapsed.TotalSeconds));
        });
        foreach (var group in failed.GroupBy(f => f.Error.GetType().Name + " " + (f.Error.StackTrace ?? "").Split('\n').FirstOrDefault(l => l.Contains(" in ", StringComparison.Ordinal))?.Trim()).OrderByDescending(g => g.Count()))
            Console.WriteLine($"  {group.Count(),4} × {group.Key}: {group.First().Error.Message}  ({string.Join(", ", group.Take(3).Select(f => f.Name))})");
        foreach (var (name, seconds) in slow.OrderByDescending(s => s.Seconds).Take(3).Where(s => s.Seconds > 1))
            Console.WriteLine($"  {seconds,5:0.0} s  {name}");
        Console.WriteLine($"odf: {done} files read, {refused} refused, {failed.Count} failed, {watch.Elapsed.TotalSeconds:0.0} s");
    }

    static void Convert(IEnumerable<string> names, Func<string, (string From, string To)> files, bool force, bool toOdf)
    {
        PowerPointSession? powerPoint = null;
        WordSession? word = null;
        var (done, failed) = (0, 0);
        var watch = Stopwatch.StartNew();
        try
        {
            foreach (var name in names)
            {
                var (from, to) = files(name);
                if (!File.Exists(from))
                {
                    Console.WriteLine($"  missing  {name}");
                    continue;
                }
                if (!force && File.Exists(to))
                    continue;
                Directory.CreateDirectory(Path.GetDirectoryName(to)!);
                try
                {
                    var password = Repo.DeckPassword(name);
                    if (Repo.IsDocument(name))
                    {
                        word ??= new WordSession { StepLimit = TimeSpan.FromSeconds(120) };
                        word.SaveAs(from, to, toOdf ? WdFormatOpenDocumentText : WdFormatDocumentDefault, password);
                    }
                    else
                    {
                        powerPoint ??= new PowerPointSession { StepLimit = TimeSpan.FromSeconds(120) };
                        powerPoint.SaveAs(from, to, toOdf ? PpSaveAsOpenDocumentPresentation : PpSaveAsOpenXmlPresentation, password);
                    }
                    done++;
                }
                catch (Exception e)
                {
                    // COM failures arrive as whatever exception their HRESULT maps to: each is this file's failure.
                    failed++;
                    Console.WriteLine($"  failed   {name}: {e.Message.Split('\n')[0].Trim()}");
                    if (powerPoint is { Broken: true })
                    {
                        powerPoint.Dispose();
                        powerPoint = null;
                    }
                    if (word is { Broken: true })
                    {
                        word.Dispose();
                        word = null;
                    }
                }
            }
        }
        finally
        {
            powerPoint?.Dispose();
            word?.Dispose();
        }
        Console.WriteLine($"odf: {done} files saved by Office, {failed} failed, {watch.Elapsed.TotalSeconds:0} s");
    }
}
