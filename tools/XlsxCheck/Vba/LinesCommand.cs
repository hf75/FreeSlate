using System.IO.Compression;
using System.Runtime.Versioning;
using System.Text;
using FreeSlate.Vba;
using XlsxCheck.Excel;

namespace XlsxCheck.Vba;

/// <summary>
/// The text of modules as Office's editor writes it: case of names and words, blanks, numbers. Excel shows it in what it saves of a workbook whose project has the text alone: it reads the
/// lines as its editor reads typed ones and writes them anew. The questions stand in questions/vba/lines/*.bas, modules begun by "'== name", Excel's texts beside them (".saved").
/// </summary>
public sealed class LinesCommand : ICheckCommand
{
    public string Name => "vba-lines";

    public string Help => "vba-lines [file…] [--ask]        the lines of modules as the engine's editor writes them beside Excel's; --ask asks Excel";

    static string Folder => Path.Combine(VbaQuestions.Folder, "lines");

    public int Run(List<string> words, List<string> options)
    {
        var files = Directory.GetFiles(Folder, "*.bas").Where(f => words.Count == 0 || words.Any(w => f.Contains(w, StringComparison.OrdinalIgnoreCase))).Order(StringComparer.Ordinal).ToList();
        if (options.Contains("--ask"))
        {
            if (!OperatingSystem.IsWindows())
                return 1;
            if (!OwnDesktop.IsHere)
                return OwnDesktop.RunAgain();
            Ask(files);
            return 0;
        }
        var (same, other) = (0, 0);
        foreach (var file in files.Where(f => File.Exists(Path.ChangeExtension(f, ".saved"))))
        {
            var asked = Modules(File.ReadAllText(file));
            var wanted = Modules(File.ReadAllText(Path.ChangeExtension(file, ".saved")));
            var project = new VbaProject();
            // The modules every workbook has stand before.
            project.Add(VbaModuleKind.Document, "ThisWorkbook");
            project.Add(VbaModuleKind.Document, "Sheet1");
            foreach (var (name, text) in asked)
                project.Add(IsClass(name) ? VbaModuleKind.Class : VbaModuleKind.Standard, name, text);
            new VbaEditor(new VbaMachine(project)).Rewrite(withLibraries: false);
            foreach (var (name, text) in asked)
            {
                var (typed, excel, ours) = (text.Split('\n'), wanted.Find(w => w.Name == name).Text.Split('\n'), project[name]!.Code.ReplaceLineEndings("\n").Split('\n'));
                for (var i = 0; i < Math.Max(excel.Length, ours.Length); i++)
                {
                    if (excel.ElementAtOrDefault(i) == ours.ElementAtOrDefault(i))
                    {
                        same++;
                        continue;
                    }
                    if (other++ < 60 || options.Contains("--all"))
                        Console.WriteLine($"  {name} {i + 1}: {typed.ElementAtOrDefault(i)}\n      Excel {excel.ElementAtOrDefault(i)}\n      ours  {ours.ElementAtOrDefault(i)}");
                }
            }
        }
        Console.WriteLine($"vba-lines: {same} lines as Excel, {other} otherwise");
        return other > 0 ? 1 : 0;
    }

    static bool IsClass(string name) => name.StartsWith("Class", StringComparison.Ordinal);

    internal static List<(string Name, string Text)> Modules(string text)
    {
        var modules = new List<(string, string)>();
        foreach (var part in text.ReplaceLineEndings("\n").Split("'== ")[1..])
        {
            var end = part.IndexOf('\n');
            modules.Add((part[..end].Trim(), part[(end + 1)..]));
        }
        return modules;
    }

    [SupportedOSPlatform("windows")]
    static void Ask(List<string> files)
    {
        using var turn = new ExcelTurn();
        turn.WaitOne();
        using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(60) };
        var folder = Directory.CreateTempSubdirectory("freeslate-vba-").FullName;
        try
        {
            foreach (var file in files)
            {
                var modules = Modules(File.ReadAllText(file));
                var (path, copy) = (Path.Combine(folder, "asked.xlsm"), Path.Combine(folder, "saved.xlsm"));
                File.Delete(copy);
                File.WriteAllBytes(path, MacroBook.Make([.. modules.Select(m => IsClass(m.Name) ? (m.Name, MacroBook.ClassHead + m.Text) : m)]));
                excel.Application.AutomationSecurity = 1;
                object book = excel.Open(path);
                excel.Application.AutomationSecurity = 3;
                excel.Step(() => ((dynamic)book).SaveCopyAs(copy));
                ExcelSession.Close(book);
                using var zip = ZipFile.OpenRead(copy);
                using var stream = zip.GetEntry("xl/vbaProject.bin")!.Open();
                var bytes = new MemoryStream();
                stream.CopyTo(bytes);
                var project = VbaProject.Read(bytes.ToArray());
                var text = new StringBuilder();
                foreach (var (name, _) in modules)
                    text.Append("'== ").Append(name).Append('\n').Append(project[name]!.Code.ReplaceLineEndings("\n"));
                File.WriteAllText(Path.ChangeExtension(file, ".saved"), text.ToString(), new UTF8Encoding(false));
                Console.WriteLine($"{Path.GetFileName(file)}: {modules.Count} modules");
            }
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }
}
