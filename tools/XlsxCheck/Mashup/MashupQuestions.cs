using System.Text;
using System.Text.Json;

namespace XlsxCheck.Mashup;

/// <summary>
/// A file of expressions in M and what Excel made of them (tests/corpus/xlsx/questions/m): a line that begins with "?"
/// asks for the value of an expression, lines after it that are indented go on with it; "name := expression" gives a
/// name to a value the expressions below may use; "#" begins a comment. "?!" asks an expression on its own, one that
/// may end the evaluation it is part of. "query name = expression" is a query of the workbook: in a file that has some,
/// every question is a query of its own too, so that it sees the others as those of a workbook see one another.
/// "! names.xlsx" says in which of the files (<see cref="MashupFiles"/>) the expressions stand, where they ask for the
/// workbook they are in. The answers stand beside the file, one line of JSON for each question.
/// </summary>
public sealed class MashupQuestions
{
    public sealed record Question(string Text, bool Alone, int Line);

    public List<Question> Asked { get; } = [];

    /// <summary>The names the file defines, with their expressions.</summary>
    public List<(string Name, string Text)> Names { get; } = [];

    /// <summary>The workbook the expressions stand in; null for an empty one.</summary>
    public string? Workbook { get; private set; }

    /// <summary>The queries of the workbook the questions are asked in.</summary>
    public List<(string Name, string Text)> Queries { get; } = [];

    public static MashupQuestions Read(string file)
    {
        var questions = new MashupQuestions();
        var lines = File.ReadAllLines(file);
        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            if (line.Length == 0 || line[0] == '#' && !line.StartsWith("#(", StringComparison.Ordinal))
                continue;
            var start = i;
            var text = new StringBuilder(line);
            while (i + 1 < lines.Length && lines[i + 1].Length > 0 && lines[i + 1][0] is ' ' or '\t')
                text.Append('\n').Append(lines[++i]);
            var all = text.ToString();
            if (all[0] == '?')
            {
                var alone = all.StartsWith("?!", StringComparison.Ordinal);
                questions.Asked.Add(new Question(all[(alone ? 2 : 1)..].Trim(), alone, start + 1));
            }
            else if (all.StartsWith("! ", StringComparison.Ordinal))
                questions.Workbook = all[2..].Trim();
            else if (all.StartsWith("query ", StringComparison.Ordinal) && all.IndexOf(" = ", StringComparison.Ordinal) is var sign && sign > 0)
                questions.Queries.Add((all[6..sign].Trim(), all[(sign + 3)..].Trim()));
            else if (all.IndexOf(":=", StringComparison.Ordinal) is var at && at > 0)
                questions.Names.Add((all[..at].Trim(), all[(at + 2)..].Trim()));
            else
                throw new FormatException($"{file}, line {start + 1}: neither a question nor a name.");
        }
        return questions;
    }

    public static string AnswersOf(string file) => Path.ChangeExtension(file, ".answers");

    /// <summary>What Excel answered: the head line (when and where it was asked) and the answers by question.</summary>
    public static (JsonElement Head, Dictionary<string, string> Answers) Answers(string file)
    {
        var answers = new Dictionary<string, string>(StringComparer.Ordinal);
        JsonElement head = default;
        var path = AnswersOf(file);
        if (!File.Exists(path))
            return (head, answers);
        foreach (var line in File.ReadLines(path))
        {
            if (line.Length == 0)
                continue;
            var item = JsonDocument.Parse(line).RootElement;
            if (item.TryGetProperty("q", out var question))
                answers[question.GetString()!] = item.GetProperty("a").GetString()!;
            else
                head = item;
        }
        return (head, answers);
    }

    static readonly JsonSerializerOptions Plain = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    /// <summary>
    /// An answer without what Excel tells of its own functions and constants in metadata: their names and descriptions
    /// (these are Microsoft's texts and nothing the engine is to say), marks for what is to be kept out of its logs, and
    /// the buttons its connectors have in the window for new queries.
    /// </summary>
    public static string Undocumented(string answer)
    {
        for (var from = 0; ;)
        {
            var at = answer.IndexOf(" meta [", from, StringComparison.Ordinal);
            if (at < 0)
                return answer;
            from = at + 7;
            var name = answer.AsSpan(from);
            if (!name.StartsWith("Documentation.") && !name.StartsWith("Is.Pii") && !name.StartsWith("DataSource.") && !name.StartsWith("Publish ="))
                continue;
            // To the bracket that closes the record; those in texts do not count.
            var (end, depth, quoted) = (from, 1, false);
            for (; end < answer.Length && depth > 0; end++)
            {
                switch (answer[end])
                {
                    case '\\' when quoted:
                        end++;
                        break;
                    case '"':
                        quoted = !quoted;
                        break;
                    case '[' when !quoted:
                        depth++;
                        break;
                    case ']' when !quoted:
                        depth--;
                        break;
                }
            }
            answer = answer.Remove(at, end - at);
            from = at;
        }
    }

    public static void Write(string file, IReadOnlyDictionary<string, object> head, IEnumerable<(string Question, string Answer)> answers)
    {
        var text = new StringBuilder();
        text.Append(JsonSerializer.Serialize(head, Plain)).Append('\n');
        foreach (var (question, answer) in answers)
            text.Append("{\"q\":").Append(JsonSerializer.Serialize(question, Plain)).Append(",\"a\":").Append(JsonSerializer.Serialize(answer, Plain)).Append("}\n");
        File.WriteAllText(AnswersOf(file), text.ToString(), new UTF8Encoding(false));
    }

    /// <summary>The function that writes a value as a text, in M.</summary>
    public static string Describe => File.ReadAllText(Path.Combine(Repo.Corpus, "questions", "m", "describe.pq"));

    /// <summary>A text as M writes it in an expression.</summary>
    public static string Quoted(string text)
    {
        var quoted = new StringBuilder("\"");
        foreach (var c in text)
        {
            quoted.Append(c switch { '"' => "\"\"", '\n' => "#(lf)", '\r' => "#(cr)", '\t' => "#(tab)", '#' => "#(#)", _ => c.ToString() });
        }
        return quoted.Append('"').ToString();
    }

    /// <summary>What adds the names of the file to a record of names, in M.</summary>
    public string Named => Names.Count == 0 ? "" : " & [" + string.Join(", ", Names.Select(n => $"#\"{n.Name}\" = {MashupFiles.With(n.Text)}")) + "]";

    /// <summary>
    /// The query that evaluates some of the questions: a table of their numbers and the texts of their values. Each is
    /// evaluated from its text, so that one that is no expression at all has an error of its own.
    /// </summary>
    /// <param name="messages">Whether the answers tell the messages of all errors, in the language of the Excel that answers.</param>
    public string Query(IReadOnlyList<Question> questions, bool messages = false)
    {
        if (Queries.Count > 0)
            return QueryOfQueries(questions, messages);
        var query = new StringBuilder("let\n    Describe = ").Append(Describe).Append(",\n    Names = #shared").Append(Named).Append(",\n    Asked = {\n");
        for (var i = 0; i < questions.Count; i++)
            query.Append("        ").Append(Quoted(MashupFiles.With(questions[i].Text))).Append(i + 1 < questions.Count ? ",\n" : "\n");
        query.Append("    }\nin\n    #table(type table [n = number, v = text], List.Transform(List.Positions(Asked), (i) => {i, Describe(() => Expression.Evaluate(Asked{i}, Names), Asked{i}, ").Append(messages ? "true" : "false").Append(")}))\n");
        return query.ToString();
    }

    /// <summary>What stands in the place of a query whose text is no formula.</summary>
    public const string Refused = "error [Reason = \"Refused\"]";

    /// <summary>The name of the query that holds a question.</summary>
    public static string NameOf(int question) => $"Question {question + 1}";

    /// <summary>The query that describes the values of queries, each of which is a question.</summary>
    static string QueryOfQueries(IReadOnlyList<Question> questions, bool messages)
    {
        var query = new StringBuilder("let\n    Describe = ").Append(Describe).Append(",\n    Asked = {\n");
        for (var i = 0; i < questions.Count; i++)
            query.Append("        {() => #\"").Append(NameOf(i)).Append("\", ").Append(Quoted(questions[i].Text)).Append(i + 1 < questions.Count ? "},\n" : "}\n");
        return query.Append("    }\nin\n    #table(type table [n = number, v = text], List.Transform(List.Positions(Asked), (i) => {i, Describe(Asked{i}{0}, Asked{i}{1}, ")
            .Append(messages ? "true" : "false").Append(")}))\n").ToString();
    }
}
