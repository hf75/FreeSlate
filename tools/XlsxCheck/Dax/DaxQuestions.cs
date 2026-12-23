using System.Text;

namespace XlsxCheck.Dax;

/// <summary>A question in DAX: what is asked, as the file writes it, and as a query.</summary>
public sealed record DaxQuestion(int Line, string Text, string Query, bool Scalar, bool Ordered);

/// <summary>
/// A file of questions in DAX (tests/corpus/xlsx/questions/dax/NN-name.txt):
/// <code>
/// model star                      the model all questions are put to (models/star.txt)
/// define MEASURE Sales[x] = …     stands before each of the following questions, in one DEFINE; "define" alone ends it
/// = SUM(Sales[Amount])            a value
/// ? VALUES(Sales[Item])           a table
/// ! DEFINE … EVALUATE …           a whole query
/// </code>
/// A line that begins with blanks goes on with the one before.
/// </summary>
public sealed class DaxQuestions
{
    public string Path { get; private init; } = "";
    public string Model { get; private set; } = "";
    public List<DaxQuestion> Questions { get; } = [];

    public string Answers => System.IO.Path.ChangeExtension(Path, ".answers");

    public static string Folder => System.IO.Path.Combine(Repo.Corpus, "questions", "dax");

    public static List<DaxQuestions> All(List<string> filters) =>
        [.. Directory.GetFiles(Folder, "*.txt").Order(StringComparer.Ordinal)
            .Where(f => filters.Count == 0 || filters.Any(w => System.IO.Path.GetFileName(f).Contains(w, StringComparison.OrdinalIgnoreCase))).Select(Read)];

    public static DaxQuestions Read(string path)
    {
        var file = new DaxQuestions { Path = path };
        var define = "";
        var lines = File.ReadAllLines(path);
        for (var i = 0; i < lines.Length; i++)
        {
            var start = i;
            if (lines[i].Length == 0 || lines[i][0] == '#')
                continue;
            var text = new StringBuilder(lines[i].TrimEnd());
            while (i + 1 < lines.Length && lines[i + 1].Length > 0 && char.IsWhiteSpace(lines[i + 1][0]))
                text.Append('\n').Append(lines[++i].Trim());
            var whole = text.ToString();
            var rest = whole.Length > 2 ? whole[2..].Trim() : "";
            switch (whole[0])
            {
                case '=':
                    file.Questions.Add(new DaxQuestion(start + 1, define + whole, $"{(define.Length > 0 ? "DEFINE " + define + "\n" : "")}EVALUATE ROW(\"v\", {rest}\n)", true, false));
                    break;
                case '?':
                    file.Questions.Add(new DaxQuestion(start + 1, define + whole, $"{(define.Length > 0 ? "DEFINE " + define + "\n" : "")}EVALUATE {rest}", false, rest.Contains("ORDER BY", StringComparison.OrdinalIgnoreCase)));
                    break;
                case '!':
                    file.Questions.Add(new DaxQuestion(start + 1, whole, rest, false, rest.Contains("ORDER BY", StringComparison.OrdinalIgnoreCase)));
                    break;
                default:
                    if (whole.StartsWith("model ", StringComparison.Ordinal))
                    {
                        // The answers of a file belong to one state of one model.
                        if (file.Questions.Count > 0)
                            throw new FormatException($"{System.IO.Path.GetFileName(path)}, line {start + 1}: the model is named before the first question.");
                        file.Model = whole[6..].Trim();
                    }
                    else if (whole == "define")
                        define = "";
                    else if (whole.StartsWith("define ", StringComparison.Ordinal))
                        define += (define.Length > 0 ? " " : "") + whole[7..].Trim() + " ";
                    else
                        throw new FormatException($"{System.IO.Path.GetFileName(path)}, line {start + 1}: {whole}");
                    break;
            }
        }
        return file;
    }

    /// <summary>A question on one line, by which its answer is found.</summary>
    public static string Key(DaxQuestion question) => question.Text.Replace("\t", " ", StringComparison.Ordinal).Replace("\n", " ", StringComparison.Ordinal);

    /// <summary>The kept answers by question; empty where there are none or where they belong to another state of the model.</summary>
    public Dictionary<string, string> Load(string hash)
    {
        var kept = new Dictionary<string, string>(StringComparer.Ordinal);
        if (!File.Exists(Answers))
            return kept;
        var lines = File.ReadAllLines(Answers);
        if (lines.Length == 0 || !lines[0].EndsWith(hash, StringComparison.Ordinal))
            return kept;
        foreach (var line in lines.Skip(1))
        {
            var tab = line.IndexOf('\t');
            if (tab > 0)
                kept[line[..tab]] = line[(tab + 1)..];
        }
        return kept;
    }

    public void Save(string version, string hash, Dictionary<string, string> answers)
    {
        var text = new StringBuilder($"# Excel {version}, model {Model} {hash}\n");
        foreach (var question in Questions)
        {
            if (answers.TryGetValue(Key(question), out var answer))
                text.Append(Key(question)).Append('\t').Append(answer).Append('\n');
        }
        File.WriteAllText(Answers, text.ToString(), new UTF8Encoding(false));
    }
}
