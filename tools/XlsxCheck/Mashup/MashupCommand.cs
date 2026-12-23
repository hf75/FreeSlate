using System.Globalization;
using System.Runtime.Versioning;
using System.Text;

namespace XlsxCheck.Mashup;

/// <summary>The formula language of Power Query: its questions put to Excel, and the engine held against the answers.</summary>
public sealed class MashupCommand : ICheckCommand
{
    public string Name => "m";

    public string Help => """
        [file…]          evaluate the expressions of questions/m with the engine and hold their values against
                         Excel's; --list names what differs, --all also what is known to and what Excel was not asked
        m ask [file…]    ask Excel for the values of expressions that are new or changed; --redo asks all again
        m try file…      ask Excel and print what it answers, without keeping it; --messages with the words of its errors
        m files          make the files the questions read (questions/m/files) anew
        """;

    static string Folder => Path.Combine(Repo.Corpus, "questions", "m");

    public int Run(List<string> words, List<string> options)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var command = words.FirstOrDefault();
        if (command == "files")
        {
            MashupFiles.Make();
            return 0;
        }
        if (command is "ask" or "try")
        {
            if (!OperatingSystem.IsWindows())
            {
                Console.Error.WriteLine("This needs Excel and therefore Windows.");
                return 1;
            }
            return command == "ask" ? Ask(Files(words.Skip(1)), options.Contains("--redo")) : Try(words.Skip(1), options.Contains("--query"), options.Contains("--messages"));
        }
        return MashupCheck.Run(Files(words), options.Contains("--list") || options.Contains("--all"), options.Contains("--all"));
    }

    public static List<string> Files(IEnumerable<string> named)
    {
        var files = new List<string>();
        foreach (var name in named)
        {
            if (File.Exists(name))
                files.Add(name);
            else
                files.AddRange(Directory.GetFiles(Folder, "*.txt").Where(f => Path.GetFileName(f).Contains(name, StringComparison.OrdinalIgnoreCase)));
        }
        if (!named.Any())
            files.AddRange(Directory.GetFiles(Folder, "*.txt"));
        files.Sort(StringComparer.Ordinal);
        return files;
    }

    [SupportedOSPlatform("windows")]
    static int Try(IEnumerable<string> files, bool show, bool messages)
    {
        using var excel = new MashupExcel();
        foreach (var file in files)
        {
            var questions = MashupQuestions.Read(file);
            using var web = questions.Asked.Exists(q => MashupWeb.IsAsked(q.Text)) || questions.Names.Exists(n => MashupWeb.IsAsked(n.Text)) ? new MashupWeb() : null;
            if (show)
                Console.WriteLine(questions.Query(questions.Asked));
            var answers = excel.Ask(questions, questions.Asked, messages);
            foreach (var question in questions.Asked)
                Console.WriteLine($"{question.Text}\n    {answers[question.Text]}");
        }
        return 0;
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> files, bool redo)
    {
        MashupExcel? excel = null;
        try
        {
            foreach (var file in files)
            {
                var questions = MashupQuestions.Read(file);
                var (_, known) = MashupQuestions.Answers(file);
                if (redo)
                    known.Clear();
                var open = questions.Asked.Where(q => !known.ContainsKey(q.Text)).DistinctBy(q => q.Text).ToList();
                if (open.Count > 0)
                {
                    excel ??= new MashupExcel();
                    using var web = open.Exists(q => MashupWeb.IsAsked(q.Text)) || questions.Names.Exists(n => MashupWeb.IsAsked(n.Text)) ? new MashupWeb() : null;
                    foreach (var (question, answer) in excel.Ask(questions, open))
                        known[question] = MashupQuestions.Undocumented(answer);
                }
                var asked = questions.Asked.Select(q => q.Text).Distinct().ToList();
                if (open.Count > 0 || asked.Count != known.Count)
                {
                    var head = new Dictionary<string, object> { ["excel"] = excel?.Version ?? "", ["asked"] = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) };
                    MashupQuestions.Write(file, head, asked.Select(q => (q, known[q])));
                }
                Console.WriteLine($"{Path.GetFileName(file)}: {asked.Count} questions, {open.Count} asked now, {asked.Count(q => known[q].StartsWith("failed: ", StringComparison.Ordinal))} failed");
            }
        }
        finally
        {
            excel?.Dispose();
        }
        return 0;
    }
}
