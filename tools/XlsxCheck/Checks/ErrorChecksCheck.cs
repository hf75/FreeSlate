using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine's error checks (Worksheet.ErrorChecks) against Excel's: the files of
/// tests/corpus/xlsx/questions/errorchecks have small sheets, each filled by some lines, and what Excel says of each
/// cell (Range.Errors). `errorchecks ask` puts them to Excel anew. See the README of the questions for the words.
/// </summary>
public sealed class ErrorChecksCheck : ICheckCommand
{
    public string Name => "errorchecks";

    public string Help => "errorchecks [file…]        which error checks cells fail against Excel's answers; errorchecks ask [file…] asks them";

    /// <summary>A small sheet: how it is filled, line by line, which cells are asked for, and what Excel says of them.</summary>
    internal sealed class Case
    {
        public string Name = "";
        public readonly List<(string Cells, string What, string Value)> Steps = [];
        public string Asked = "";
        public string? Answer;

        /// <summary>What the engine answers otherwise and why that stays so: a cell and a check ("H3:10"), or a step Excel refuses and the engine takes ("refused:B4").</summary>
        public readonly Dictionary<string, string> Known = new(StringComparer.Ordinal);
    }

    static string Folder => Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "errorchecks");

    /// <summary>The verbs behind a range; anything else is what its cells hold.</summary>
    static readonly string[] Verbs = ["old", "array", "typed", "number", "locked", "hide", "list", "valid", "noblank", "table", "merge", "name", "protect", "clear", "delete", "insert", "ignore"];

    internal static List<Case> Read(string path)
    {
        var cases = new List<Case>();
        foreach (var raw in File.ReadLines(path))
        {
            var line = raw.TrimEnd();
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("== ", StringComparison.Ordinal))
                cases.Add(new Case { Name = line[3..] });
            else if (cases.Count == 0)
                throw new FormatException($"{path}: a sheet begins with '== name'");
            else if (line[0] == '?')
                cases[^1].Asked = line[1..].Trim();
            else if (line[0] == '>')
                cases[^1].Answer = line[1..].Trim();
            else if (line[0] == '~')
            {
                var known = line[1..].Trim().Split(' ', 2);
                cases[^1].Known.Add(known[0], known.Length > 1 ? known[1] : throw new FormatException($"{path}: '{line}' gives no reason"));
            }
            else
            {
                var words = line.Trim().Split(' ', 3);
                var verb = words.Length > 1 && Verbs.Contains(words[1]) ? words[1] : "";
                cases[^1].Steps.Add((words[0], verb, verb.Length > 0 ? words.Length > 2 ? words[2] : "" : line.Trim()[words[0].Length..].TrimStart()));
            }
        }
        return cases;
    }

    /// <summary>Writes the answers into the file, behind the question of each sheet.</summary>
    internal static void Write(string path, IReadOnlyList<Case> cases)
    {
        var text = new StringBuilder();
        var at = -1;
        foreach (var line in File.ReadAllLines(path))
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
                at++;
            if (line.StartsWith('>'))
                continue;
            text.Append(line).Append('\n');
            if (line.StartsWith('?') && cases[at].Answer is { } answer)
                text.Append(answer.Length > 0 ? "> " + answer : ">").Append('\n');
        }
        File.WriteAllText(path, text.ToString());
    }

    public int Run(List<string> words, List<string> options)
    {
        var asking = words.FirstOrDefault() == "ask";
        var files = words.Skip(asking ? 1 : 0).Select(w => File.Exists(w) ? w : Path.Combine(Folder, w + ".txt")).ToList();
        if (files.Count == 0)
            files = [.. Directory.GetFiles(Folder, "*.txt").Order(StringComparer.Ordinal)];
        if (asking)
            return OperatingSystem.IsWindows() ? ErrorChecksTruth.Run(files) : 1;
        var lines = new SortedDictionary<string, string>(StringComparer.Ordinal);
        // For each check how many cells fail it in both, in Excel alone and in the engine alone.
        var (both, excelOnly, engineOnly) = (new int[Refused + 1], new int[Refused + 1], new int[Refused + 1]);
        var (sheets, alike, apart, left) = (0, 0, 0, 0);
        foreach (var file in files)
        {
            var asked = Read(file).Where(c => c.Answer != null).ToList();
            var answers = asked.AsParallel().AsOrdered().WithDegreeOfParallelism(4).Select(ErrorChecksSheets.Ask).ToList();
            for (var i = 0; i < asked.Count; i++)
            {
                var (excel, engine) = (Cells(asked[i].Answer!), Cells(answers[i].Answer));
                var otherwise = new List<string>();
                var known = new HashSet<string>(asked[i].Known.Keys, StringComparer.Ordinal);
                foreach (var cell in excel.Keys.Union(engine.Keys))
                {
                    // A cell whose formula the engine cannot work out has no value to be checked.
                    if (answers[i].Missing.Contains(cell))
                    {
                        left++;
                        continue;
                    }
                    int[] theirs = excel.GetValueOrDefault(cell) ?? [], ours = engine.GetValueOrDefault(cell) ?? [];
                    foreach (var check in theirs.Union(ours).Order())
                    {
                        var (said, found) = (theirs.Contains(check), ours.Contains(check));
                        if (said != found && known.Remove(check == 0 ? cell : $"{cell}:{check}"))
                        {
                            apart++;
                            continue;
                        }
                        (said && found ? both : said ? excelOnly : engineOnly)[check]++;
                        if (said != found)
                            otherwise.Add($"{cell}:{(said ? "-" : "+")}{check}");
                    }
                }
                // What was known to differ and does not any more is a fault of the list.
                otherwise.AddRange(known.Select(k => $"{k}:as-Excel"));
                sheets++;
                if (otherwise.Count == 0)
                    alike++;
                else if (options.Contains("--verbose"))
                    Console.WriteLine($"{Path.GetFileNameWithoutExtension(file)}: {asked[i].Name}: {string.Join(' ', otherwise)}");
                lines[$"{Path.GetFileNameWithoutExtension(file)}: {asked[i].Name}"] = otherwise.Count == 0 ? $"ok {excel.Count}" : $"otherwise {string.Join(' ', otherwise.Take(20))}";
            }
        }
        for (var check = 0; check <= Refused; check++)
        {
            if (both[check] + excelOnly[check] + engineOnly[check] > 0)
                Console.WriteLine($"  {(check == 0 ? "refused" : check == Refused ? "rules" : "check " + check),-9} {both[check],6} cells as Excel, {excelOnly[check],4} in Excel alone, {engineOnly[check],4} in the engine alone");
        }
        Console.WriteLine($"errorchecks: {sheets} sheets, {alike} as Excel, {sheets - alike} otherwise; {apart} answers known to differ, {left} cells the engine does not calculate");
        Baseline.Update("errorchecks", lines);
        return 0;
    }

    /// <summary>Behind Excel's ten checks (XlErrorChecks), on sheets with validations: that the cell's value is none its rule allows (Range.Validation.Value), in a table or outside.</summary>
    internal const int Refused = 11;

    /// <summary>An answer by cells: "A1:3 C6:5,9"; a step that was refused stands as the check 0 of its cells.</summary>
    static Dictionary<string, int[]> Cells(string answer)
    {
        var cells = new Dictionary<string, int[]>(StringComparer.Ordinal);
        foreach (var word in answer.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            var cut = word.LastIndexOf(':');
            if (word.StartsWith("refused:", StringComparison.Ordinal))
                cells[word] = [0];
            else
                cells[word[..cut]] = [.. word[(cut + 1)..].Split(',').Select(i => int.Parse(i, CultureInfo.InvariantCulture))];
        }
        return cells;
    }

    /// <summary>What a value of a case is: a number, a logical value, a text between quotes or behind an apostrophe.</summary>
    internal static object Value(string text) =>
        text is "TRUE" or "FALSE" ? text == "TRUE"
        : text.Length > 1 && text[0] == '"' && text[^1] == '"' ? text[1..^1].Replace("\"\"", "\"")
        : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : text;
}
