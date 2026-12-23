using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using XlsxCheck.Excel;

namespace XlsxCheck.Vba;

/// <summary>
/// A file of questions about VBA (tests/corpus/xlsx/questions/vba/*.bas): modules, each begun by a line "'== name", or
/// "'== name class" for a class, whose functions without arguments are the questions. What a function returns is its answer, a
/// line of it for each thing asked, so that one function can ask a whole table. Functions that must not compile stand in modules
/// of their own. Excel's answers stand beside the file (".answers"). The functions that write values down are in "_helpers.bas", a module
/// every file has that does not bring them itself.
/// </summary>
public sealed partial class VbaQuestions
{
    public required string Path { get; init; }
    public required List<(string Name, string Source)> Modules { get; init; }
    public required List<(string Module, string Function)> Functions { get; init; }
    public required string Hash { get; init; }

    public string Name => System.IO.Path.GetFileNameWithoutExtension(Path);
    public string AnswersPath => System.IO.Path.ChangeExtension(Path, ".answers");

    public static string Folder => System.IO.Path.Combine(Repo.Corpus, "questions", "vba");

    public static List<VbaQuestions> All(IReadOnlyList<string> filters) =>
        [.. Directory.GetFiles(Folder, "*.bas").Where(f => !System.IO.Path.GetFileName(f).StartsWith('_')).Order(StringComparer.Ordinal).Select(Read)
            .Where(q => filters.Count == 0 || filters.Any(f => q.Name.Contains(f, StringComparison.OrdinalIgnoreCase)))];

    public static VbaQuestions Read(string path)
    {
        var text = File.ReadAllText(path, Encoding.UTF8).ReplaceLineEndings("\n");
        var modules = new List<(string Name, string Source)>();
        var functions = new List<(string, string)>();
        var (name, isClass) = ("Module1", false);
        var body = new StringBuilder();
        foreach (var line in text.Split('\n'))
        {
            if (!line.StartsWith("'== ", StringComparison.Ordinal))
            {
                body.Append(line).Append('\n');
                continue;
            }
            Close();
            var words = line[4..].Split(' ', StringSplitOptions.RemoveEmptyEntries);
            (name, isClass) = (words[0], words.Length > 1 && words[1] == "class");
        }
        Close();
        if (!text.Contains("Function Show(", StringComparison.Ordinal))
            modules.Add(("Helpers", File.ReadAllText(System.IO.Path.Combine(Folder, "_helpers.bas"), Encoding.UTF8).ReplaceLineEndings("\n")));
        return new VbaQuestions
        {
            Path = path, Modules = modules, Functions = functions, AsksCompiler = text.StartsWith("' Compiled one by one", StringComparison.Ordinal),
            Hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..16],
        };

        void Close()
        {
            var source = body.ToString();
            body.Clear();
            if (source.Trim().Length == 0)
                return;
            if (!isClass)
            {
                foreach (Match m in Question().Matches(source))
                    functions.Add((name, m.Groups[1].Value));
            }
            modules.Add((name, isClass ? MacroBook.ClassHead + source : source));
        }
    }

    [GeneratedRegex(@"^(?:Public )?(?:Static )?Function (\w+)\(\)", RegexOptions.Multiline | RegexOptions.IgnoreCase)]
    private static partial Regex Question();

    /// <summary>
    /// Whether the questions are which programs compile (the file begins with "' Compiled one by one"): each module is asked in a workbook of its own.
    /// </summary>
    public required bool AsksCompiler { get; init; }

    /// <summary>Excel's answers as kept, by function; null where the file has none or was changed since.</summary>
    public Dictionary<string, string[]>? Answers(bool current = true)
    {
        if (!File.Exists(AnswersPath))
            return null;
        var lines = File.ReadAllLines(AnswersPath, Encoding.UTF8);
        if (current && !lines[0].Contains("hash=" + Hash, StringComparison.Ordinal))
            return null;
        var answers = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        var (name, from) = ("", 1);
        for (var i = 1; i <= lines.Length; i++)
        {
            if (i < lines.Length && !lines[i].StartsWith("== ", StringComparison.Ordinal))
                continue;
            if (name.Length > 0)
                answers[name] = lines[from..i];
            if (i < lines.Length)
                (name, from) = (lines[i][3..], i + 1);
        }
        return answers;
    }

    public void Keep(IReadOnlyList<string> answers, string version)
    {
        var text = new StringBuilder($"# hash={Hash} excel={version} asked={DateTime.Now:yyyy-MM-dd}\n");
        for (var i = 0; i < answers.Count; i++)
        {
            text.Append("== ").Append(Functions[i].Function).Append('\n');
            foreach (var line in Lines(answers[i]))
                text.Append(line).Append('\n');
        }
        File.WriteAllText(AnswersPath, text.ToString(), new UTF8Encoding(false));
    }

    /// <summary>An answer as lines of a text file: what does not show in one is written as \x07 or \u2028, a backslash as two.</summary>
    public static string[] Lines(string answer)
    {
        var text = new StringBuilder(answer.Length);
        foreach (var c in answer)
        {
            if (c == '\n')
                text.Append(c);
            else if (c == '\\')
                text.Append("\\\\");
            else if (c < ' ' || c is '\x7F')
                text.Append("\\x").Append(((int)c).ToString("X2"));
            else if (c is >= '\x80' and < '\xA0' or '\xAD' or >= '\u2000' and < '\u2010' or '\u2028' or '\u2029' or >= '\uD800' and < '\uF900' or >= '\uFFF0' || char.IsWhiteSpace(c) && c != ' ')
                text.Append("\\u").Append(((int)c).ToString("X4"));
            else
                text.Append(c);
        }
        return text.ToString().TrimEnd('\n').Split('\n');
    }
}

/// <summary>Has Excel answer the questions about VBA, those new or changed or all (--redo).</summary>
public sealed class VbaAskCommand : ICheckCommand
{
    public string Name => "vba-ask";

    public string Help => "vba-ask [file…] [--redo]            asks Excel the questions about VBA in questions/vba (those new or changed)";

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows())
            return 1;
        var files = VbaQuestions.All(words).Where(q => options.Contains("--redo") || q.Answers() == null).ToList();
        if (files.Count == 0)
        {
            Console.WriteLine("vba-ask: nothing new to ask");
            return 0;
        }
        return OwnDesktop.IsHere ? Ask(files) : OwnDesktop.RunAgain();
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<VbaQuestions> files)
    {
        using var turn = new ExcelTurn();
        turn.WaitOne();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var folder = Directory.CreateTempSubdirectory("freeslate-vba-").FullName;
        try
        {
            var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(30) };
            var taken = clock.Elapsed;
            foreach (var file in files)
            {
                var from = clock.Elapsed;
                List<string> answers;
                if (file.AsksCompiler)
                {
                    answers = [];
                    foreach (var (module, function) in file.Functions)
                    {
                        answers.AddRange(MacroSession.Run(excel, folder, [.. file.Modules.Where(m => m.Name == module || m.Name == "Helpers")], [module + "." + function]));
                        if (!excel.Broken)
                            continue;
                        // Others wait for Excel too: nobody has it for longer than some minutes.
                        if ((clock.Elapsed - taken).TotalSeconds > 150)
                        {
                            turn.Release();
                            Thread.Sleep(2000);
                            turn.WaitOne();
                            taken = clock.Elapsed;
                        }
                        excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(30) };
                    }
                }
                else
                    answers = MacroSession.Run(excel, folder, [.. file.Modules], [.. file.Functions.Select(f => f.Module + "." + f.Function)]);
                if (excel.Broken)
                {
                    // One program that hangs takes its Excel with it: the next file gets another.
                    Console.WriteLine($"{file.Name}: Excel stopped answering at {file.Functions[Math.Max(0, answers.Count - 1)].Function}: {answers.LastOrDefault()}");
                    excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(30) };
                    continue;
                }
                file.Keep(answers, excel.Version);
                Console.WriteLine($"{file.Name}: {answers.Count} functions, {answers.Sum(a => VbaQuestions.Lines(a).Length)} answers, {answers.Count(a => a.StartsWith("failed: ", StringComparison.Ordinal))} refused or stopped, {(clock.Elapsed - from).TotalSeconds:0.0} s");
            }
            excel.Dispose();
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
        Console.WriteLine($"vba-ask: {clock.Elapsed.TotalSeconds:0} s with Excel");
        return 0;
    }
}
