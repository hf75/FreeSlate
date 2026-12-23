using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Xlsx;

namespace XlsxCheck.Cube;

/// <summary>What a question asks for.</summary>
public enum CubeAsked
{
    /// <summary>= expression: a value in MDX.</summary>
    Value,

    /// <summary>? set: the members and tuples of a set.</summary>
    Set,

    /// <summary>! SELECT …: the table a query gives.</summary>
    Query,

    /// <summary>A1 =CUBEVALUE(…): what a cell shows.</summary>
    Cell,
}

/// <param name="Text">The question on one line, by which its answer is found.</param>
/// <param name="What">The expression, the set, the query or the formula.</param>
/// <param name="Cell">The place of the formula.</param>
/// <param name="Part">The part of the file it is in: Excel gets the formulas of each in a workbook of its own.</param>
public sealed partial record CubeQuestion(int Line, string Text, CubeAsked Asked, string What, string Cell = "", int Part = 0)
{
    /// <summary>The cells and ranges a formula names.</summary>
    public List<RangeRef> Places => [.. CellNames().Matches(Quoted().Replace(What, "\"\"")).Select(m => RangeRef.Parse(m.Value))];

    [GeneratedRegex("\"[^\"]*\"")]
    private static partial Regex Quoted();

    [GeneratedRegex(@"\b[A-Z]{1,2}[0-9]{1,3}(:[A-Z]{1,2}[0-9]{1,3})?\b")]
    private static partial Regex CellNames();

    /// <summary>The query in MDX that answers it.</summary>
    public string Query => Asked switch
    {
        CubeAsked.Value => $"WITH MEMBER [Measures].[v] AS {What} SELECT {{[Measures].[v]}} ON COLUMNS FROM [Model]",
        CubeAsked.Set => $"WITH MEMBER [Measures].[v] AS SetToStr({What}) SELECT {{[Measures].[v]}} ON COLUMNS FROM [Model]",
        _ => What,
    };
}

/// <summary>
/// A file of questions about cubes (tests/corpus/xlsx/questions/cube/NN-name.txt):
/// <code>
/// model shop                              the model all questions are put to (models/shop.txt)
/// = [Products].[Color].&amp;[Red].Name        a value in MDX
/// ? [Products].[Color].Members            a set
/// ! SELECT … ON COLUMNS FROM [Model]      a whole query
/// B2 =CUBEVALUE("ThisWorkbookDataModel",A1)   a formula in a cell of the workbook with the model; V stands for this name of the connection
/// otherwise: reason                       the engine is meant to answer the next question in another way
/// ---                                     the formulas from here on are asked in another workbook: Excel asks for several at once, where one fault spoils all
/// </code>
/// </summary>
public sealed class CubeQuestions
{
    public string Path { get; private init; } = "";
    public string Model { get; private set; } = "";
    public List<CubeQuestion> Questions { get; } = [];

    /// <summary>Questions the engine is meant to answer in another way than Excel, each with the reason: a line "otherwise: reason" stands before it.</summary>
    public Dictionary<string, string> Meant { get; } = [];

    public string Name => System.IO.Path.GetFileNameWithoutExtension(Path);
    public string Answers => System.IO.Path.ChangeExtension(Path, ".answers");

    static string Folder => System.IO.Path.Combine(Repo.Corpus, "questions", "cube");

    public static List<CubeQuestions> All(List<string> filters) =>
        [.. Directory.GetFiles(Folder, "??-*.txt").Order(StringComparer.Ordinal)
            .Where(f => filters.Count == 0 || filters.Any(w => System.IO.Path.GetFileName(f).Contains(w, StringComparison.OrdinalIgnoreCase))).Select(Read)];

    static CubeQuestions Read(string path)
    {
        var file = new CubeQuestions { Path = path };
        var lines = File.ReadAllLines(path);
        var (meant, part) = ("", 0);
        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i].Trim();
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("model ", StringComparison.Ordinal))
            {
                file.Model = line[6..].Trim();
                continue;
            }
            if (line.StartsWith("otherwise: ", StringComparison.Ordinal))
            {
                meant = line[11..].Trim();
                continue;
            }
            if (line == "---")
            {
                part++;
                continue;
            }
            var space = line.IndexOf(' ');
            var (word, rest) = (line[..space], line[(space + 1)..].Trim());
            file.Questions.Add(word switch
            {
                "=" => new(i + 1, line, CubeAsked.Value, rest),
                "?" => new(i + 1, line, CubeAsked.Set, rest),
                "!" => new(i + 1, line, CubeAsked.Query, rest),
                _ when rest.StartsWith('=') => new(i + 1, line, CubeAsked.Cell, rest[1..].Replace("(V", "(\"ThisWorkbookDataModel\"", StringComparison.Ordinal), word, part),
                _ => throw new FormatException($"{System.IO.Path.GetFileName(path)}, line {i + 1}: {line}"),
            });
            if (meant.Length > 0)
                file.Meant[line] = meant;
            meant = "";
        }
        return file;
    }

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
            if (answers.TryGetValue(question.Text, out var answer))
                text.Append(question.Text).Append('\t').Append(answer).Append('\n');
        }
        File.WriteAllText(Answers, text.ToString(), new UTF8Encoding(false));
    }
}
