using System.Diagnostics;
using System.Globalization;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Mashup;

/// <summary>
/// Excel as it evaluates M: a hidden workbook with one query, whose text is changed and refreshed for each batch of
/// expressions, and whose table gives the answers.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class MashupExcel : IDisposable
{
    readonly ExcelTurn turn = new();
    ExcelSession? excel;
    dynamic? book, table;

    /// <summary>The file the queries stand in, a copy of which is opened; null for a new workbook.</summary>
    string? home;

    public MashupExcel()
    {
        if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
            throw new TimeoutException("Other runs have held Excel for 30 minutes; try again.");
    }

    public string Version => (excel ??= new ExcelSession()).Version;

    /// <summary>Gives the turn to the next run and waits for another: no run holds Excel for long.</summary>
    public void Yield()
    {
        Close();
        turn.Release();
        turn.WaitOne(TimeSpan.FromMinutes(30));
        held.Restart();
    }

    readonly Stopwatch held = Stopwatch.StartNew();

    /// <summary>How long this run has had its turn.</summary>
    public TimeSpan Held => held.Elapsed;

    /// <summary>Evaluates a query that gives a table of numbers and texts; null with the reason where Excel does not.</summary>
    /// <param name="query">The query.</param>
    /// <param name="others">Queries that stand beside it in the workbook.</param>
    /// <param name="failure">Why there is no table.</param>
    public Dictionary<int, string>? Rows(string query, IReadOnlyList<(string Name, string Text)> others, out string? failure)
    {
        failure = null;
        var watch = Stopwatch.StartNew();
        try
        {
            excel ??= new ExcelSession { StepLimit = TimeSpan.FromSeconds(150) };
            return excel.Step(() => Refresh(query, others));
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            failure = (e.InnerException ?? e).Message.ReplaceLineEndings(" ");
            if (excel!.Broken)
            {
                excel = null;
                (book, table) = (null, null);
            }
            if (Environment.GetEnvironmentVariable("M_TIMES") != null)
                Console.Error.WriteLine($"  failed after {watch.ElapsedMilliseconds} ms");
            return null;
        }
        finally
        {
            if (Environment.GetEnvironmentVariable("M_TIMES") != null)
                Console.Error.WriteLine($"  {watch.ElapsedMilliseconds} ms for {query.Length} characters");
        }
    }

    /// <summary>The queries beside the one that answers.</summary>
    readonly HashSet<string> beside = [];

    Dictionary<int, string> Refresh(string query, IReadOnlyList<(string Name, string Text)> others)
    {
        dynamic app = excel!.Application;
        if (book == null)
        {
            dynamic made = home == null ? app.Workbooks.Add() : app.Workbooks.Open(home, 0, true);
            made.Queries.FastCombine = true;
            made.Queries.Add("Answers", query);
            dynamic sheet = home == null ? made.Worksheets[1] : made.Worksheets.Add();
            dynamic listed = sheet.ListObjects.Add(0, "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Answers;Extended Properties=\"\"", Type.Missing, 1, sheet.Range["A1"]);
            listed.QueryTable.CommandType = 2;
            listed.QueryTable.CommandText = "SELECT * FROM [Answers]";
            listed.QueryTable.BackgroundQuery = false;
            (book, table) = (made, listed);
            beside.Clear();
        }
        foreach (var name in beside)
            book!.Queries[name].Delete();
        beside.Clear();
        foreach (var (name, text) in others)
        {
            try
            {
                book!.Queries.Add(name, text);
            }
            catch (System.Runtime.InteropServices.COMException)
            {
                book!.Queries.Add(name, MashupQuestions.Refused);
            }
            beside.Add(name);
        }
        book!.Queries["Answers"].Formula = query;
        table!.QueryTable.Refresh(false);
        object[,] values = table.Range.Value2;
        var rows = new Dictionary<int, string>();
        for (var r = 2; r <= values.GetLength(0); r++)
        {
            if (values[r, 1] is double number)
                rows[(int)number] = Convert.ToString(values[r, 2], CultureInfo.InvariantCulture) ?? "";
        }
        return rows;
    }

    void Close()
    {
        CloseBook();
        excel?.Dispose();
        excel = null;
    }

    void CloseBook()
    {
        if (excel is { Broken: false } && book != null)
        {
            try
            {
                book!.Close(false);
            }
            catch (Exception e) when (e is System.Runtime.InteropServices.COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
            }
        }
        (book, table) = (null, null);
    }

    public void Dispose()
    {
        Close();
        turn.Dispose();
    }

    /// <summary>
    /// The answers to some questions, in batches; a batch Excel gives up on is asked again in halves, down to the
    /// question that ends an evaluation.
    /// </summary>
    public Dictionary<string, string> Ask(MashupQuestions file, IReadOnlyList<MashupQuestions.Question> questions, bool messages = false)
    {
        const int Batch = 250, Characters = 24000;
        var stands = file.Workbook == null ? null : Path.Combine(MashupFiles.Folder, file.Workbook);
        if (stands != home)
        {
            CloseBook();
            home = stands;
        }
        var answers = new Dictionary<string, string>(StringComparer.Ordinal);
        var work = new Stack<List<MashupQuestions.Question>>();
        var batch = new List<MashupQuestions.Question>();
        var length = 0;
        foreach (var question in questions)
        {
            if (question.Alone)
            {
                work.Push([question]);
                continue;
            }
            if (batch.Count == Batch || length + question.Text.Length > Characters)
            {
                work.Push(batch);
                (batch, length) = ([], 0);
            }
            batch.Add(question);
            length += question.Text.Length + 20;
        }
        if (batch.Count > 0)
            work.Push(batch);
        while (work.TryPop(out var some))
        {
            if (Held > TimeSpan.FromMinutes(2.5))
                Yield();
            (string, string)[] others = file.Queries.Count == 0 ? [] : [.. file.Queries, .. some.Select((q, i) => (MashupQuestions.NameOf(i), q.Text))];
            var rows = Rows(file.Query(some, messages), others, out var failure);
            if (rows == null && some.Count > 1)
            {
                work.Push(some[(some.Count / 2)..]);
                work.Push(some[..(some.Count / 2)]);
                continue;
            }
            for (var i = 0; i < some.Count; i++)
                answers[some[i].Text] = MashupFiles.Without(rows == null ? "failed: " + failure : rows.GetValueOrDefault(i, "nothing"));
        }
        return answers;
    }
}
