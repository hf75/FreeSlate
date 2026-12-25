using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace XlsxCheck.Make;

/// <summary>A line of a script: an operation, its words and its values given by name (key=value).</summary>
public sealed class MakeLine
{
    public int Number;
    public string Source = "";

    /// <summary>The name of the script the line stands in ("23-errors").</summary>
    public string Script = "";
    public string Op = "";
    public readonly List<string> Words = [];
    public readonly Dictionary<string, string> Named = new(StringComparer.Ordinal);

    /// <summary>The words that stood in quotes: texts, not numbers.</summary>
    public readonly HashSet<int> Quoted = [];

    public string this[int word] => word < Words.Count ? Words[word] : throw new FormatException($"Line {Number}: {Op} needs more words.");
    public string? Get(string key) => Named.GetValueOrDefault(key);
    public bool Has(string key) => Named.ContainsKey(key);
    public bool? Flag(string key) => Get(key) is { } text ? text == "1" : null;
    public double? Number_(string key) => Get(key) is { } text ? double.Parse(text, CultureInfo.InvariantCulture) : null;

    public static MakeLine Parse(string source, int number)
    {
        var line = new MakeLine { Number = number, Source = source };
        var i = 0;
        while (i < source.Length)
        {
            if (source[i] == ' ')
            {
                i++;
                continue;
            }
            var word = new StringBuilder();
            string? key = null;
            var quoted = false;
            while (i < source.Length && source[i] != ' ')
            {
                if (source[i] == '"')
                {
                    quoted = true;
                    for (i++; i < source.Length; i++)
                    {
                        if (source[i] == '"')
                        {
                            if (i + 1 < source.Length && source[i + 1] == '"')
                                i++;
                            else
                                break;
                        }
                        if (source[i] == '\\' && i + 1 < source.Length && source[i + 1] is 'n' or 't')
                            word.Append(source[++i] == 'n' ? '\n' : '\t');
                        else
                            word.Append(source[i]);
                    }
                    i++;
                    continue;
                }
                if (source[i] == '=' && key == null && !quoted && word.Length > 0 && char.IsLetter(word[0]))
                {
                    (key, _) = (word.ToString(), word.Clear());
                    i++;
                    continue;
                }
                word.Append(source[i++]);
            }
            if (key != null)
                line.Named[key] = word.ToString();
            else if (line.Op.Length == 0)
                line.Op = word.ToString();
            else
            {
                if (quoted)
                    line.Quoted.Add(line.Words.Count);
                line.Words.Add(word.ToString());
            }
        }
        return line;
    }
}

/// <summary>A block of a script: a new workbook and what is made of it, line by line.</summary>
public sealed class MakeBlock
{
    public string Name = "";
    public readonly List<MakeLine> Lines = [];
    public readonly List<string> Sheets = [];

    /// <summary>What stands behind "given": the engine does it, and both sides begin with the workbook it saved then. For what Excel cannot be told to do.</summary>
    public readonly List<MakeLine> Given = [];

    public string Hash
    {
        get
        {
            var bytes = SHA256.HashData(Encoding.UTF8.GetBytes(string.Join("\n", Given.Select(l => "given " + l.Source).Concat(Lines.Select(l => l.Source)).Prepend(string.Join("|", Sheets)))));
            return Convert.ToHexString(bytes, 0, 6);
        }
    }

    /// <summary>The blocks of a script: each begins with "== name"; "base Sheet1 Data" names the sheets of its workbook.</summary>
    public static List<MakeBlock> Read(string path)
    {
        var blocks = new List<MakeBlock>();
        var number = 0;
        foreach (var raw in File.ReadLines(path))
        {
            number++;
            var line = raw.Trim();
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("== ", StringComparison.Ordinal))
            {
                blocks.Add(new MakeBlock { Name = line[3..].Trim() });
                continue;
            }
            if (blocks.Count == 0)
                throw new FormatException($"{path}, line {number}: a block begins with '== name'.");
            var given = line.StartsWith("given ", StringComparison.Ordinal);
            var parsed = MakeLine.Parse(given ? line["given ".Length..] : line, number);
            parsed.Script = Path.GetFileNameWithoutExtension(path);
            if (given)
                blocks[^1].Given.Add(parsed);
            else if (parsed.Op == "base")
                blocks[^1].Sheets.AddRange(parsed.Words);
            else
                blocks[^1].Lines.Add(parsed);
        }
        foreach (var block in blocks.Where(b => b.Sheets.Count == 0))
            block.Sheets.AddRange(["Sheet1", "Sheet2"]);
        return blocks;
    }

    /// <summary>
    /// A block only the engine makes: an Excel without a window on screen does not freeze panes, and some things it lets nobody but
    /// its user do (the block says engine-only). Excel opens what the engine made of it (XlsxCheck reopened).
    /// </summary>
    public bool EngineOnly => Lines.Any(l => l.Op is "freeze" or "unfreeze" or "engine-only");

    /// <summary>Whether the block fits rows to their content: their heights are compared then.</summary>
    public bool FitsRows => Lines.Exists(l => l.Op == "height" && l[1] == "auto");

    /// <summary>Whether the block begins with a workbook that lies beside the scripts.</summary>
    public bool FromFile => Sheets is [var file] && file.EndsWith(".xlsx", StringComparison.Ordinal);

    /// <summary>The workbook a block begins with, open.</summary>
    public FreeSlate.Workbook Book() => FromFile ? FreeSlate.Workbook.Open(Base()) : FreeSlate.Workbook.Create([.. Sheets]);

    /// <summary>
    /// The workbook a block begins with, as the engine makes a new one, or one beside the scripts ("base views/views.xlsx"): both
    /// sides begin with the same file.
    /// </summary>
    public byte[] Base()
    {
        if (FromFile)
            return File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions", "make", Sheets[0]));
        using var book = Book();
        // The Excel the scripts were given to is a German one: a new sheet's columns are 10 digits wide.
        if (!FromFile)
            book.Culture = FreeSlate.Xlsx.Culture.DeDE;
        if (Given.Count > 0 && MakeEngine.Do(book, this, Given) is [var refused, ..])
            throw new FormatException($"{Name}: {refused}");
        return book.ToArray();
    }
}

/// <summary>Excel's answers to a script: for each block, by its name and the hash of its lines, what the saved workbook says.</summary>
public static class MakeAnswers
{
    public sealed record Answer(string Hash, List<string> Facts);

    public static string PathOf(string script) => Path.ChangeExtension(script, ".answers");

    public static Dictionary<string, Answer> Load(string script)
    {
        var answers = new Dictionary<string, Answer>(StringComparer.Ordinal);
        if (!File.Exists(PathOf(script)))
            return answers;
        Answer? open = null;
        foreach (var line in File.ReadLines(PathOf(script)))
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
            {
                var cut = line.LastIndexOf('\t');
                answers[line[3..cut]] = open = new Answer(line[(cut + 1)..], []);
            }
            else if (line.Length > 0 && line[0] != '#')
                open?.Facts.Add(line);
        }
        return answers;
    }

    public static void Save(string script, IReadOnlyList<MakeBlock> blocks, Dictionary<string, Answer> answers, string version)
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
        }
    }
}
