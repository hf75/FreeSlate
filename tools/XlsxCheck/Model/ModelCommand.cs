using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;

namespace XlsxCheck.Model;

/// <summary>The checks of data models: those Excel made, read and held against what it says about them, and those the engine made, in Excel.</summary>
sealed class ModelCommand : ICheckCommand
{
    public string Name => "model";

    public string Help => "model [names…]            data models: Excel's, read, against its answers; model make [names…] [--redo] has Excel make and tell them; model write [names…] has it open the engine's; model outside tables that come from files, both ways; model parts <workbook> <folder> writes the definitions a workbook has as XML; model corpora those of other projects' workbooks";

    public int Run(List<string> words, List<string> options)
    {
        if (words is ["make", ..] && OperatingSystem.IsWindows())
            return Make(words[1..], options.Contains("--redo"));
        if (words is ["write", ..] && OperatingSystem.IsWindows())
            return ModelWritten.Run(words[1..], options.Contains("--verbose"));
        if (words is ["outside"] && OperatingSystem.IsWindows())
            return ModelOutside.Run(options.Contains("--verbose"));
        if (words is ["parts", var workbook, var folder])
            return Parts(workbook, folder);
        if (words is ["corpora"] && OperatingSystem.IsWindows())
            return Corpora(options.Contains("--verbose"));
        return Read(words, options.Contains("--verbose"));
    }

    /// <summary>Writes the definitions of a workbook's model into a folder, to be read.</summary>
    static int Parts(string workbook, string folder)
    {
        Directory.CreateDirectory(folder);
        File.WriteAllLines(Path.Combine(folder, "facts.txt"), ModelFacts.Of(ModelFile.Read(Part(workbook))));
        foreach (var file in FreeSlate.Xlsx.Model.Storage.Backup.Read(Part(workbook)).Groups.SelectMany(g => g.Files).Where(f => f.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
            File.WriteAllText(Path.Combine(folder, file.Name.Split('\\')[^1]), FreeSlate.Xlsx.Model.Storage.DefinitionText.Read(file).ToString());
        return 0;
    }

    /// <summary>The part with the model of a workbook.</summary>
    public static byte[] Part(string workbook)
    {
        using var file = ZipFile.OpenRead(workbook);
        using var part = (file.GetEntry("xl/model/item.data") ?? throw new InvalidDataException("The workbook has no data model.")).Open();
        var bytes = new MemoryStream();
        part.CopyTo(bytes);
        return bytes.ToArray();
    }

    static int Read(List<string> names, bool verbose)
    {
        var results = new SortedDictionary<string, string>(StringComparer.Ordinal);
        foreach (var script in ModelScript.All(names))
        {
            if (script.Answered() is not { } answers)
            {
                results[script.Name] = "not asked";
                continue;
            }
            var clock = Stopwatch.StartNew();
            try
            {
                var facts = ModelFacts.Of(ModelFile.Read(Part(script.Workbook)));
                results[script.Name] = Compare(script.Name, answers, facts, verbose);
                if (results[script.Name] == "ok" && Touched(script.Workbook) is { Count: > 0 } touched)
                    results[script.Name] = "written back as it is, it changes " + string.Join(", ", touched);
                if (verbose)
                    Console.WriteLine($"  {script.Name}: {facts.Count} facts in {clock.ElapsedMilliseconds} ms");
            }
            catch (Exception e) when (e is IOException or InvalidDataException)
            {
                results[script.Name] = "failed: " + e.Message;
            }
        }
        foreach (var (name, result) in results.Where(r => r.Value != "ok"))
            Console.WriteLine($"{name}: {result}");
        Console.WriteLine($"model: {results.Values.Count(r => r == "ok")} of {results.Count} as Excel tells them");
        return results.Values.Count(r => r != "ok");
    }

    /// <summary>The parts of a workbook that say something else when its model is put into it as it was read.</summary>
    static List<string> Touched(string workbook)
    {
        Dictionary<string, byte[]> plain = Saved(false), written = Saved(true);
        return [.. plain.Keys.Union(written.Keys).Where(p => !plain.TryGetValue(p, out var a) || !written.TryGetValue(p, out var b) || !a.AsSpan().SequenceEqual(b))];

        Dictionary<string, byte[]> Saved(bool put)
        {
            using var book = Workbook.Open(workbook);
            if (put)
                book.WriteModel(book.ReadModel());
            using var parts = new ZipArchive(new MemoryStream(book.ToArray()));
            var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            foreach (var part in parts.Entries)
            {
                using var content = part.Open();
                var bytes = new MemoryStream();
                content.CopyTo(bytes);
                result.Add(part.FullName, bytes.ToArray());
            }
            return result;
        }
    }

    public static string Compare(string name, List<string> wanted, List<string> got, bool verbose)
    {
        var missing = wanted.Except(got).ToList();
        var other = got.Except(wanted).ToList();
        foreach (var line in missing.Take(verbose ? int.MaxValue : 8))
            Console.WriteLine($"  {name}: Excel  {Short(line)}");
        foreach (var line in other.Take(verbose ? int.MaxValue : 8))
            Console.WriteLine($"  {name}: engine {Short(line)}");
        return missing.Count + other.Count == 0 ? "ok" : $"{missing.Count} facts of Excel's missing, {other.Count} otherwise";

        static string Short(string line) => line.Length > 240 ? line[..240] + "…" : line;
    }

    /// <summary>
    /// The models in workbooks of other projects, held against what Excel tells of them: as they are, and written anew. What Excel answers is not
    /// kept: it is their contents.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static int Corpora(bool verbose)
    {
        var folder = Path.Combine(ModelScript.Artifacts, "corpora");
        Directory.CreateDirectory(folder);
        string plain = Path.Combine(folder, "plain.xlsx"), anew = Path.Combine(folder, "anew.xlsx");
        int all = 0, good = 0;
        using var turn = new ExcelTurn();
        turn.WaitOne();
        try
        {
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(170) };
            foreach (var name in Repo.Workbooks().Where(n => IsPlain(n) && HasModel(Repo.File(n))))
            {
                all++;
                string result;
                try
                {
                    File.Copy(Repo.File(name), plain, true);
                    var asked = new ModelExcel(excel);
                    var answers = asked.Ask(plain);
                    using var book = Workbook.Open(plain);
                    var model = book.ReadModel()!;
                    result = Compare(name, answers, ModelFacts.Of(model), verbose);
                    if (result == "ok" && Touched(plain) is { Count: > 0 } touched)
                        result = "written back as it is, it changes " + string.Join(", ", touched);
                    if (result == "ok")
                    {
                        book.WriteModel(ModelMade.Copy(model));
                        book.Save(anew);
                        result = Compare(name + " anew", asked.Ask(anew), answers, verbose);
                    }
                }
                catch (Exception e) when (ModelExcel.IsFailure(e) || e is InvalidDataException or IOException)
                {
                    result = ModelExcel.Reason(e);
                }
                good += result == "ok" ? 1 : 0;
                Console.WriteLine($"  {name}: {result}");
                if (excel.Broken)
                    break;
            }
        }
        finally
        {
            turn.Release();
        }
        Console.WriteLine($"model corpora: {good} of {all} as Excel tells them, as they are and written anew");
        return all - good;

        // Workbooks with macros are not opened, nor files made to do harm.
        static bool IsPlain(string name) => name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            && !new[] { "fuzz", "crash", "cve", "exploit", "poc" }.Any(w => Path.GetFileName(name).Contains(w, StringComparison.OrdinalIgnoreCase));

        static bool HasModel(string file)
        {
            try
            {
                using var parts = ZipFile.OpenRead(file);
                return parts.GetEntry("xl/model/item.data") != null;
            }
            catch (Exception e) when (e is InvalidDataException or IOException)
            {
                return false;
            }
        }
    }

    [SupportedOSPlatform("windows")]
    static int Make(List<string> names, bool redo)
    {
        var failed = 0;
        var scripts = ModelScript.All(names).Where(s => redo || s.Answered() == null || !File.Exists(s.Workbook)).ToList();
        if (scripts.Count == 0)
            return 0;
        var empty = Path.Combine(Path.GetTempPath(), $"freeslate-model-{Environment.ProcessId}.xlsx");
        using (var book = Workbook.Create())
            book.Save(empty);
        using var turn = new ExcelTurn();
        turn.WaitOne();
        ExcelSession? excel = null;
        try
        {
            foreach (var script in scripts)
            {
                excel ??= new ExcelSession { StepLimit = TimeSpan.FromSeconds(170) };
                var clock = Stopwatch.StartNew();
                try
                {
                    var model = new ModelExcel(excel);
                    model.Make(script, empty);
                    script.Answer("Excel " + excel.Version, model.Ask(script.Workbook));
                    Console.WriteLine($"  {script.Name}: made in {clock.Elapsed.TotalSeconds:F0} s");
                }
                catch (Exception e) when (ModelExcel.IsFailure(e))
                {
                    failed++;
                    Console.WriteLine($"  {script.Name}: {ModelExcel.Reason(e)}");
                    if (excel.Broken)
                        excel = null;
                }
            }
        }
        finally
        {
            excel?.Dispose();
            turn.Release();
            File.Delete(empty);
        }
        return failed;
    }
}
