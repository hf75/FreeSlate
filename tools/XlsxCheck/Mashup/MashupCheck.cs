using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Mashup;

namespace XlsxCheck.Mashup;

/// <summary>Evaluates the expressions of questions/m with the engine and holds their values against Excel's.</summary>
static class MashupCheck
{
    /// <summary>What the machine of the Excel that answered told it, and the files made for the questions.</summary>
    sealed class Asked(DateTime when, string? workbook) : IMashupHost
    {
        public string Region => "de-DE";
        public TimeZoneInfo TimeZone { get; } = TimeZoneInfo.FindSystemTimeZoneById("W. Europe Standard Time");
        public DateTimeOffset Now => new(when, TimeZone.GetUtcOffset(when));
        public Workbook? CurrentWorkbook { get; } = workbook == null ? null : Opened(Path.Combine(MashupFiles.Folder, workbook));
        public byte[] ReadFile(string path) => Directory.Exists(Allowed(path)) ? throw new MException("Expression.Error", "This is a folder.", MText.Of(path)) : File.ReadAllBytes(path);
        public IEnumerable<MashupFile> ReadFolder(string path) => new DirectoryInfo(Allowed(path)).EnumerateFileSystemInfos().Select(MashupFile.Of);

        static Workbook Opened(string path)
        {
            var book = Workbook.Open(path);
            // The Excel that was asked speaks German, and calls the names of its own so.
            book.Culture = FreeSlate.Xlsx.Culture.Get("de-DE");
            return book;
        }

        static string Allowed(string path) => Path.GetFullPath(path).StartsWith(MashupFiles.Folder, StringComparison.OrdinalIgnoreCase) ? path : throw new FileNotFoundException("There is no such file here.", path);
    }

    /// <summary>The questions the engine answers otherwise than Excel for a reason: known.tsv beside the questions names them with it.</summary>
    static Dictionary<(string File, string Question), string> Known(string folder)
    {
        var known = new Dictionary<(string, string), string>();
        var path = Path.Combine(folder, "known.tsv");
        if (File.Exists(path))
        {
            foreach (var line in File.ReadLines(path))
            {
                var parts = line.Split('\t');
                if (parts.Length >= 3 && line[0] != '#')
                    known[(parts[0], parts[1])] = parts[2];
            }
        }
        return known;
    }

    static string OnOneLine(string question) => question.ReplaceLineEndings(" ").Replace('\t', ' ');

    public static int Run(List<string> files, bool list, bool all)
    {
        var (asked, same, known, differ, open) = (0, 0, 0, 0, 0);
        var folders = new Dictionary<string, Dictionary<(string File, string Question), string>>(StringComparer.OrdinalIgnoreCase);
        var watch = Stopwatch.StartNew();
        foreach (var file in files)
        {
            var questions = MashupQuestions.Read(file);
            var (head, answers) = MashupQuestions.Answers(file);
            var folder = Path.GetDirectoryName(Path.GetFullPath(file))!;
            if (!folders.TryGetValue(folder, out var reasons))
                folders[folder] = reasons = Known(folder);
            var when = head.ValueKind == JsonValueKind.Object ? DateTime.Parse(head.GetProperty("asked").GetString()!, CultureInfo.InvariantCulture) : DateTime.Now;
            var (sameHere, knownHere, differHere, openHere) = (0, 0, 0, 0);
            var name = Path.GetFileName(file);
            var run = Describer(questions, when);
            foreach (var question in questions.Asked.DistinctBy(q => q.Text))
            {
                asked++;
                if (!answers.TryGetValue(question.Text, out var wanted) || wanted.StartsWith("failed: ", StringComparison.Ordinal))
                {
                    openHere++;
                    if (all)
                        Console.WriteLine($"  {name}:{question.Line} {question.Text}\n      open  {run(question)}");
                    continue;
                }
                var time = Stopwatch.StartNew();
                var got = run(question);
                if (time.ElapsedMilliseconds > 2000)
                    Console.WriteLine($"  {name}:{question.Line} {question.Text}\n      took {time.ElapsedMilliseconds} ms");
                if (got == wanted)
                {
                    sameHere++;
                    continue;
                }
                if (reasons.TryGetValue((name, OnOneLine(question.Text)), out var reason))
                {
                    knownHere++;
                    if (!all)
                        continue;
                }
                else
                    differHere++;
                if (list)
                    Console.WriteLine($"  {name}:{question.Line} {question.Text}\n      Excel {wanted}\n      here  {got}{(reason == null ? "" : "\n      known " + reason)}");
            }
            Console.WriteLine($"{name}: {sameHere} as Excel, {differHere} otherwise{(knownHere > 0 ? $", {knownHere} otherwise and known" : "")}{(openHere > 0 ? $", {openHere} without an answer" : "")}");
            (same, known, differ, open) = (same + sameHere, known + knownHere, differ + differHere, open + openHere);
        }
        Console.WriteLine($"m: {asked} expressions, {same} as Excel, {differ} otherwise{(known > 0 ? $", {known} otherwise and known" : "")}{(open > 0 ? $", {open} without an answer" : "")}, {watch.Elapsed.TotalSeconds:0.0} s");
        return differ == 0 ? 0 : 1;
    }

    /// <summary>What gives the answer the engine has for a question, written by the same function as Excel's.</summary>
    static Func<MashupQuestions.Question, string> Describer(MashupQuestions questions, DateTime when)
    {
        if (questions.Queries.Count > 0)
            return OfQueries(questions, when);
        var query = $"let\n    Describe = {MashupQuestions.Describe},\n    Names = #shared{questions.Named}\nin\n    (question as text) => Describe(() => Expression.Evaluate(question, Names), question, false)";
        return question =>
        {
            // Every question for itself, as nothing one leaves behind is to change another.
            using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(20));
            try
            {
                var describe = (MFunction)new MashupEngine(new Asked(when, questions.Workbook), limit.Token).Evaluate(query);
                return MashupFiles.Without(((MText)describe.Invoke(MText.Of(MashupFiles.With(question.Text)))).Text);
            }
            catch (MException error)
            {
                return $"broken: {error.Message} | {error.Detail}";
            }
            catch (OperationCanceledException)
            {
                return "took too long";
            }
            catch (Exception error) when (error is not OutOfMemoryException)
            {
                return "broken: " + error.GetType().Name + ": " + error.Message.ReplaceLineEndings(" ") + " " + string.Join(" < ", (error.StackTrace ?? "").Split('\n').Take(4).Select(l => l.Trim()));
            }
        };
    }

    /// <summary>The same for questions that are queries: all stand in one section, as those of a workbook do.</summary>
    static Func<MashupQuestions.Question, string> OfQueries(MashupQuestions questions, DateTime when) => question =>
    {
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        try
        {
            var section = new MashupSection();
            foreach (var (name, text) in questions.Queries.Prepend(("Answers", questions.Query([question]))).Append((MashupQuestions.NameOf(0), question.Text)))
            {
                try
                {
                    section.Add(name, text);
                }
                catch (FreeSlate.Mashup.Syntax.MashupSyntaxException)
                {
                    section.Add(name, MashupQuestions.Refused);
                }
            }
            var engine = new MashupEngine(new Asked(when, questions.Workbook), limit.Token);
            engine.Load(section);
            return ((MText)((MTable)engine.ValueOf("Answers")).At(0)!["v"]).Text;
        }
        catch (MException error)
        {
            return $"broken: {error.Message} | {error.Detail}";
        }
        catch (OperationCanceledException)
        {
            return "took too long";
        }
    };
}
