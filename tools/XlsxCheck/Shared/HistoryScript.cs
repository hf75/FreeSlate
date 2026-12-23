using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using XlsxCheck.Make;

namespace XlsxCheck.Shared;

/// <summary>What is asked of a shared workbook: commands ("reject who=Ann", "list where=A1:A9"), one after the other on a copy of it.</summary>
/// <param name="Otherwise">What the engine says other than Excel, and why is written above it in the script: "cell name Total	=Data!$A$1:$A$5", the rest of the fact left out where the engine has none.</param>
public sealed record HistoryQuestion(string Source, List<MakeLine> Commands, List<string> Otherwise);

/// <summary>
/// A block of a script in questions/history: what a workbook holds before it is shared, what one user after the other does with it,
/// and what is asked then.
/// </summary>
public sealed class HistoryBlock
{
    public string Name = "";
    public readonly List<MakeLine> Before = [];
    public readonly List<(string User, List<MakeLine> Lines)> Turns = [];
    public readonly List<HistoryQuestion> Questions = [];

    /// <summary>What the engine says otherwise of what the users did (see <see cref="HistoryQuestion.Otherwise"/>).</summary>
    public readonly List<string> Otherwise = [];
    readonly List<string> source = [];

    public string Hash => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(string.Join("\n", source))), 0, 6);

    /// <summary>Whether the block is about formats: what its cells say of them is compared then.</summary>
    public bool Formats => Before.Concat(Turns.SelectMany(t => t.Lines)).Any(l => l.Op is "format" or "enter");

    /// <summary>The user who shares the workbook, and who asks.</summary>
    public const string Host = "Zoe";

    /// <summary>
    /// When the workbook was shared, and when each user saved it, a day later each time. All of it lies in the last three weeks: Excel
    /// drops what is older than thirty days.
    /// </summary>
    public static DateTime Time(int turn) => DateTime.Today.AddDays(turn - 20).AddHours(8.5);

    /// <summary>The day "turn2" in a question stands for: the one on which the second user saved the workbook.</summary>
    public static DateTime? Day(string? when) => when is ['t', 'u', 'r', 'n', .. var turn] ? Time(int.Parse(turn, CultureInfo.InvariantCulture)).Date : null;

    public static string Folder => Path.Combine(Repo.Corpus, "questions", "history");

    public static IEnumerable<string> Scripts() => Directory.EnumerateFiles(Folder, "*.txt").Order(StringComparer.Ordinal);

    /// <summary>
    /// The blocks of a script: "== name" begins one, "by Ann" the lines of a user, "? reject who=Ann" is a question (several
    /// commands stand with " ; " between them), and "! …" below it what the engine says otherwise.
    /// </summary>
    public static List<HistoryBlock> Read(string path)
    {
        var blocks = new List<HistoryBlock>();
        var number = 0;
        foreach (var raw in File.ReadLines(path))
        {
            number++;
            var line = raw.Trim();
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("== ", StringComparison.Ordinal))
            {
                blocks.Add(new HistoryBlock { Name = line[3..].Trim() });
                continue;
            }
            var block = blocks.LastOrDefault() ?? throw new FormatException($"{path}, line {number}: a block begins with '== name'.");
            if (line.StartsWith("! ", StringComparison.Ordinal))
            {
                (block.Questions.LastOrDefault()?.Otherwise ?? block.Otherwise).Add(line[2..].Replace("\\t", "\t", StringComparison.Ordinal));
                continue;
            }
            block.source.Add(line);
            if (line.StartsWith("? ", StringComparison.Ordinal))
                block.Questions.Add(new HistoryQuestion(line[2..], [.. line[2..].Split(" ; ").Select(c => MakeLine.Parse(c.Trim(), number))], []));
            else if (line.StartsWith("by ", StringComparison.Ordinal))
                block.Turns.Add((line[3..].Trim(), []));
            else
                (block.Turns.Count > 0 ? block.Turns[^1].Lines : block.Before).Add(MakeLine.Parse(line, number));
        }
        return blocks;
    }
}
