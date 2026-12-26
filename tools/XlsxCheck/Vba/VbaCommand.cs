using System.Globalization;
using System.Text.RegularExpressions;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Has the engine's machine answer the questions about VBA and compares what it says with Excel's answers, line by line. Numbers found by coming nearer
/// step by step may differ in their last digits: those are counted for themselves.
/// </summary>
public sealed partial class VbaCommand : ICheckCommand
{
    public string Name => "vba";

    public string Help => "vba [file…] [--all] [--slow]        the answers of the engine's machine for VBA beside Excel's (questions/vba); --all shows every difference; vba members, vba corpus: vba-members, vba-corpus";

    /// <summary>What a program of the questions may do: nothing but see the day on which Excel was asked.</summary>
    internal sealed class AskHost(DateTime now) : IVbaHost
    {
        const string Temporary = @"C:\Temp";

        public VbaMemoryFiles Disk { get; } = Made();

        static VbaMemoryFiles Made()
        {
            var disk = new VbaMemoryFiles();
            disk.CreateFolder(Temporary);
            return disk;
        }

        public string? GetEnvironment(string name) => name.Equals("TEMP", StringComparison.OrdinalIgnoreCase) ? Temporary : null;

        public VbaFiles? Files => Disk;
        public DateTime Now { get; } = now;
        public List<string> Printed { get; } = [];

        public void Print(string text, bool endsLine) => Printed.Add(text);

        /// <summary>None of the questions calls a library that is there.</summary>
        public ValueTask<VbaValue> CallDeclared(VbaDeclaration declaration, VbaArguments arguments) => throw new VbaException(53, "File not found: " + declaration.Library);
    }

    public int Run(List<string> words, List<string> options)
    {
        if (words is ["members" or "corpus", ..])
            return (words[0] == "members" ? (ICheckCommand)new VbaMembersCommand() : new VbaCorpusCommand()).Run(words[1..], options);
        var (same, close, other, missing) = (0, 0, 0, 0);
        foreach (var file in VbaQuestions.All(words))
        {
            // Programs asked one by one have their answers as soon as Excel gave them.
            if (file.Answers(current: !file.AsksCompiler) is not { } answers)
            {
                Console.WriteLine($"{file.Name}: Excel was not asked yet, or the questions changed since");
                missing += file.Functions.Count;
                continue;
            }
            var unasked = file.Functions.RemoveAll(f => !answers.ContainsKey(f.Function));
            missing += unasked;
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var (s, c, o) = Compare(file, answers, options.Contains("--diff") ? -1 : options.Contains("--all") ? int.MaxValue : words.Count > 0 ? 40 : 6);
            (same, close, other) = (same + s, close + c, other + o);
            Console.WriteLine($"{file.Name}: {s} as Excel, {c} close, {o} otherwise, {clock.Elapsed.TotalSeconds:0.0} s");
        }
        Console.WriteLine($"vba: {same} answers as Excel, {close} close, {other} otherwise, {missing} not asked");
        return other > 0 ? 1 : 0;
    }

    /// <summary>What a question may take: a program that never ends is one that does not answer.</summary>
    const long MostSteps = 20_000_000;

    static (int Same, int Close, int Other) Compare(VbaQuestions file, Dictionary<string, string[]> answers, int shown)
    {
        var (same, close, other) = (0, 0, 0);
        var machine = file.InWorkbook ? null : Machine(file.Modules, file.AskedOn);
        MacroWorkbook? book = null;
        foreach (var (module, function) in file.Functions)
        {
            var wanted = answers.GetValueOrDefault(function) ?? [];
            string[] got;
            try
            {
                if (file.InWorkbook && !file.AsksCompiler && (book == null || file.IsEachAlone))
                    book = new MacroWorkbook(DialogHands.ForEngine(file.Modules), file.AskedOn, file.Beside);
                machine?.StepLimit = MostSteps;
                got = VbaQuestions.Lines(file.AsksCompiler ? Compiled(file, module, function, wanted.FirstOrDefault() ?? "") : book != null ? book.Run(module + "." + function) : machine!.Run(module + "." + function).ToText());
            }
            catch (Exception e)
            {
                got = ["failed: " + (e is VbaException error ? $"Laufzeitfehler '{error.Number}'" : e is VbaCompileException ? "Fehler beim Kompilieren" : e.GetType().Name) + ": " + e.Message + (e is VbaException { Places.Count: > 0 } v ? " at " + v.Places[0] : "")];
                // Excel says no more than which error it was.
                if (wanted.Length == 1 && Failure().Match(wanted[0]) is { Success: true } excels && got[0].StartsWith(excels.Value, StringComparison.Ordinal))
                    got = wanted;
                if (e is not (VbaException or VbaCompileException or OperationCanceledException))
                    Console.WriteLine(e.ToString());
                // As Excel's, the project stands as new after an error nobody caught.
                machine?.Reset();
            }
            if (shown < 0)
                Differ(function, wanted, got);
            var asked = Asked(file, module, function);
            for (var i = 0; i < Math.Max(wanted.Length, got.Length); i++)
            {
                var (excel, ours) = (i < wanted.Length ? wanted[i] : "(nothing)", i < got.Length ? got[i] : "(nothing)");
                // A line of a table: its cells one by one.
                var (cells, mine) = (excel.Split(" | "), ours.Split(" | "));
                if (cells.Length != mine.Length)
                    (cells, mine) = ([excel], [ours]);
                for (var j = 0; j < cells.Length; j++)
                {
                    if (cells[j] == mine[j] || Described(cells[j]) is { } number && number == Described(mine[j]))
                        same++;
                    else if (IsClose(cells[j], mine[j]))
                        close++;
                    else if (other++ < shown)
                        Console.WriteLine($"  {function} {i + 1}{(j > 0 ? $" {cells[0]} {(j <= wanted.Length ? wanted[j - 1].Split(" | ")[0] : "")}" : "")}: Excel {cells[j]}, ours {mine[j]}{(asked.Count == wanted.Length && i < asked.Count ? "    " + asked[i] : "")}");
                }
            }
        }
        return (same, close, other);
    }

    /// <summary>
    /// The lines that differ, side by side as they follow each other: what Excel alone has with "-", what we alone have with "+" (with --diff, for the order of events).
    /// </summary>
    static void Differ(string function, string[] excel, string[] ours)
    {
        // The longest common row of lines, from behind.
        var common = new int[excel.Length + 1, ours.Length + 1];
        for (var i = excel.Length - 1; i >= 0; i--)
        {
            for (var j = ours.Length - 1; j >= 0; j--)
                common[i, j] = excel[i] == ours[j] || IsClose(excel[i], ours[j]) ? common[i + 1, j + 1] + 1 : Math.Max(common[i + 1, j], common[i, j + 1]);
        }
        for (var (i, j) = (0, 0); i < excel.Length || j < ours.Length;)
        {
            if (i < excel.Length && j < ours.Length && (excel[i] == ours[j] || IsClose(excel[i], ours[j])))
                (i, j) = (i + 1, j + 1);
            else if (j == ours.Length || i < excel.Length && common[i + 1, j] >= common[i, j + 1])
                Console.WriteLine($"  {function} {i + 1} - {excel[i++]}");
            else
                Console.WriteLine($"  {function} {i + 1} + {ours[j++]}");
        }
    }

    internal static VbaMachine Machine(IEnumerable<(string Name, string Source)> modules, DateTime now)
    {
        var project = new VbaProject();
        foreach (var (name, source) in modules)
            project.Add(source.StartsWith(MacroBook.ClassHead, StringComparison.Ordinal) ? VbaModuleKind.Class : VbaModuleKind.Standard, name, source);
        return new VbaMachine(project, new AskHost(now), Culture.DeDE);
    }

    /// <summary>What a module of one's own says when it does not compile: Excel's answer where the first error means the same.</summary>
    static string Compiled(VbaQuestions file, string module, string function, string wanted)
    {
        try
        {
            // What the compiler says to Excel's objects is asked in a workbook.
            if (file.InWorkbook)
                return new MacroWorkbook(DialogHands.ForEngine(file.ModulesOf(module)), file.AskedOn, file.Beside).Run(module + "." + function);
            var machine = Machine(file.ModulesOf(module), file.AskedOn);
            machine.StepLimit = MostSteps;
            return machine.Run(module + "." + function).ToText();
        }
        catch (VbaCompileException e)
        {
            return CompileMessages.Same(wanted, e.Errors[0].Code) ? wanted : $"{e.Errors[0].Code}: {e.Errors[0].Message}";
        }
    }

    /// <summary>The lines of a function that note one answer each.</summary>
    static List<string> Asked(VbaQuestions file, string module, string function)
    {
        var source = file.Modules.Find(m => m.Name == module).Source;
        var head = Regex.Match(source, @"Function " + function + @"\(\)[^\n]*\n(.*?)\nEnd Function", RegexOptions.Singleline | RegexOptions.IgnoreCase);
        return [.. head.Groups[1].Value.Split('\n').Where(l => Noted().IsMatch(l)).Select(l => l.Trim())];
    }

    [GeneratedRegex(@"^failed: (Laufzeitfehler '\d+'|Fehler beim Kompilieren)")]
    private static partial Regex Failure();

    /// <summary>An error with its description behind it, "E92:For loop not initialized", without that: Excel's is German.</summary>
    static string? Described(string cell) => cell.IndexOf('E') is >= 0 and var at && Description().Match(cell, at) is { Success: true } match ? cell[..match.Groups[1].Index] : null;

    [GeneratedRegex(@"E-?\d+:(\p{L}[^;|]*)$")]
    private static partial Regex Description();

    [GeneratedRegex(@"(^|: |Then )\s*P ")]
    private static partial Regex Noted();

    static bool IsClose(string a, string b)
    {
        if (a.Length < 2 || b.Length < 2 || a[0] != b[0] || a[0] is not ('D' or 'S' or 'T'))
            return false;
        return Number(a) is { } x && Number(b) is { } y && Math.Abs(x - y) <= 1e-9 * Math.Max(Math.Abs(x), Math.Abs(y));

        static double? Number(string text)
        {
            var end = text.IndexOf('=');
            if (end > 0 && long.TryParse(text.AsSpan(end + 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var bits))
                return BitConverter.Int64BitsToDouble(bits);
            return double.TryParse((end > 0 ? text[1..end] : text[1..]).Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null;
        }
    }
}
