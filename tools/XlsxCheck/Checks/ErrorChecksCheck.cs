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
    }

    static string Folder => Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "errorchecks");

    /// <summary>The verbs behind a range; anything else is what its cells hold.</summary>
    static readonly string[] Verbs = ["old", "array", "typed", "number", "locked", "hide", "list", "valid", "table", "merge", "name", "protect", "clear", "delete", "insert", "ignore"];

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
        return 0;
    }

    /// <summary>What a value of a case is: a number, a logical value, a text between quotes or behind an apostrophe.</summary>
    internal static object Value(string text) =>
        text is "TRUE" or "FALSE" ? text == "TRUE"
        : text.Length > 1 && text[0] == '"' && text[^1] == '"' ? text[1..^1].Replace("\"\"", "\"")
        : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : text;
}
