using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace XlsxCheck.Shared;

/// <summary>What Excel says to a block of a script in questions/history: of what its users did, and to each question.</summary>
public sealed record HistoryAnswer(string Hash, List<string> Facts, List<(string Question, List<string> Facts)> Answers)
{
    /// <summary>What the logs say, a list for each time the workbook was saved (see <see cref="HistoryFacts.Saves"/>).</summary>
    public List<List<string>> Saves
    {
        get
        {
            var saves = new List<List<string>>();
            foreach (var fact in Facts)
            {
                if (fact.StartsWith("save ", StringComparison.Ordinal))
                    saves.Add([fact]);
                else if (fact.StartsWith("log ", StringComparison.Ordinal))
                    saves[^1].Add(fact);
            }
            return saves;
        }
    }
}

/// <summary>The answers kept beside a script, and how others are held against them.</summary>
public static partial class HistoryAnswers
{
    public static string PathOf(string script) => Path.ChangeExtension(script, ".answers");

    public static Dictionary<string, HistoryAnswer> Load(string script)
    {
        var answers = new Dictionary<string, HistoryAnswer>(StringComparer.Ordinal);
        if (!File.Exists(PathOf(script)))
            return answers;
        HistoryAnswer? open = null;
        foreach (var line in File.ReadLines(PathOf(script)))
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
            {
                var cut = line.LastIndexOf('\t');
                answers[line[3..cut]] = open = new HistoryAnswer(line[(cut + 1)..], [], []);
            }
            else if (line.StartsWith("? ", StringComparison.Ordinal))
                open!.Answers.Add((line[2..], []));
            else if (line.Length > 0 && line[0] != '#')
                (open!.Answers.Count > 0 ? open.Answers[^1].Facts : open.Facts).Add(line);
        }
        return answers;
    }

    public static void Save(string script, IReadOnlyList<HistoryBlock> blocks, Dictionary<string, HistoryAnswer> answers, string version)
    {
        using var writer = new StreamWriter(PathOf(script), false, new UTF8Encoding(false)) { NewLine = "\n" };
        writer.WriteLine("# " + version);
        foreach (var block in blocks)
        {
            if (!answers.TryGetValue(block.Name, out var answer))
                continue;
            writer.WriteLine($"== {block.Name}\t{answer.Hash}");
            foreach (var fact in answer.Facts)
                writer.WriteLine(fact);
            foreach (var (question, facts) in answer.Answers)
            {
                writer.WriteLine("? " + question);
                foreach (var fact in facts)
                    writer.WriteLine(fact);
            }
        }
    }

    /// <summary>What two lists of facts differ in, a line each; nothing where they say the same in the same order.</summary>
    /// <param name="otherwise">What is wanted of the engine in place of Excel's facts of the same beginning, up to the tab, one after the other; "- text" for facts that are not wanted at all, "-1 text" for the first of them, "+ text" behind it for one in their place.</param>
    /// <param name="lost">Whether the references a change took cells from are held against each other too: not where changes were taken back, for these say what the cells show anyway.</param>
    public static string Difference(IReadOnlyList<string> excel, IReadOnlyList<string> given, IReadOnlyList<string> otherwise, bool lost)
    {
        var wanted = Comparable(excel, lost);
        var place = -1;
        var next = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var other in otherwise)
        {
            if (other.StartsWith("- ", StringComparison.Ordinal))
            {
                place = wanted.FindIndex(f => f.StartsWith(other[2..], StringComparison.Ordinal));
                wanted.RemoveAll(f => f.StartsWith(other[2..], StringComparison.Ordinal));
                continue;
            }
            if (other.StartsWith("-1 ", StringComparison.Ordinal))
            {
                place = wanted.FindIndex(f => f.StartsWith(other[3..], StringComparison.Ordinal));
                if (place >= 0)
                    wanted.RemoveAt(place);
                continue;
            }
            if (other.StartsWith("+ ", StringComparison.Ordinal))
            {
                wanted.Insert(place < 0 ? wanted.Count : place++, other[2..]);
                continue;
            }
            var key = other.Split('\t')[0];
            var at = wanted.FindIndex(next.GetValueOrDefault(key), f => f.Split('\t')[0] == key);
            if (at >= 0)
                wanted.RemoveAt(at);
            if (!other.Contains('\t'))
                continue;
            // A cell Excel says nothing of stands among the others by its name.
            if (at < 0 && key.StartsWith("cell ", StringComparison.Ordinal))
                at = wanted.FindIndex(f => !f.StartsWith("cell ", StringComparison.Ordinal) || string.CompareOrdinal(f.Split('\t')[0], key) > 0);
            at = at < 0 ? wanted.Count : at;
            wanted.Insert(at, other);
            next[key] = at + 1;
        }
        // Excel does not always tell which token of a formula a reference is; the engine does.
        var said = Comparable(given, lost);
        for (var i = 0; i < wanted.Count; i++)
        {
            if (wanted[i].Contains(Untold, StringComparison.Ordinal) && !said.Contains(wanted[i]) && said.FindIndex(f => Index().Replace(f, Untold, 1) == wanted[i]) is >= 0 and var at)
                said[at] = wanted[i];
        }
        if (wanted.SequenceEqual(said, StringComparer.Ordinal))
            return "";
        var (missing, more) = (Less(wanted, said), Less(said, wanted));
        if (missing.Count + more.Count == 0)
            return "\n      another order:" + string.Concat(said.Select(f => "\n        " + f));
        return string.Concat(missing.Select(f => "\n      Excel   " + f)) + string.Concat(more.Select(f => "\n      engine  " + f));
    }

    /// <summary>
    /// The facts without what the engine does not write: changes of formats and notes and names that belong to a view, which have no number,
    /// with the saves that have no others. Formats are not held against each other (Excel writes out all of a font), only whether there are
    /// any: the cells say what comes back. A number is the same with fifteen digits and with seventeen. Of the format of a line that comes back
    /// Excel says it holds for the cells that were there before; those of others that wait for the line it says twice.
    /// </summary>
    static List<string> Comparable(IReadOnlyList<string> facts, bool lost)
    {
        var said = Said(facts, lost);
        return [.. said.Where((f, i) => i == 0 || f != said[i - 1] || !f.StartsWith("log   <rcc rId=\"0\"", StringComparison.Ordinal))];
    }

    [GeneratedRegex("(?<=^log   <rfmt sheetId=\"[0-9]+\" xfDxf=\"1\" sqref=\")(?:[A-Z]+([0-9]+):[A-Z]+\\1|([A-Z]+)[0-9]+:\\2[0-9]+)(?=\")")]
    private static partial Regex Line();

    static List<string> Said(IReadOnlyList<string> facts, bool lost) =>
    [
        .. facts.Where(f => !(f.StartsWith("save ", StringComparison.Ordinal) && !f.Contains(" minRId=", StringComparison.Ordinal))
                && !(f.StartsWith("log <", StringComparison.Ordinal) && (f[5..].StartsWith("rfmt ", StringComparison.Ordinal) || f[5..].StartsWith("rcmt ", StringComparison.Ordinal) || f[5..].StartsWith("rdn rId=\"0\"", StringComparison.Ordinal)))
                && (lost || !f.StartsWith("log   <undo ", StringComparison.Ordinal)))
            .Select(f => f.StartsWith("log ", StringComparison.Ordinal) ? Number().Replace(Format().Replace(f, "<$1 />"), m => "<v>" + double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture) + "</v>") : f)
            .Select(f => Line().Replace(f, m => m.Groups[1].Value + m.Groups[2].Value)),
    ];

    [GeneratedRegex("<(odxf|ndxf|dxf)>.*?</\\1>")]
    private static partial Regex Format();

    [GeneratedRegex("<v>(-?[0-9][0-9.]*(?:E[-+]?[0-9]+)?)</v>")]
    private static partial Regex Number();

    const string Untold = "index=\"65535\"";

    /// <summary>What a list has more than another, each entry as often as it stands there.</summary>
    static List<string> Less(List<string> list, List<string> other)
    {
        var left = other.CountBy(f => f).ToDictionary(StringComparer.Ordinal);
        var rest = new List<string>();
        foreach (var fact in list)
        {
            if (left.GetValueOrDefault(fact) is > 0 and var count)
                left[fact] = count - 1;
            else
                rest.Add(fact);
        }
        return rest;
    }

    [GeneratedRegex("index=\"[0-9]+\"")]
    private static partial Regex Index();
}
