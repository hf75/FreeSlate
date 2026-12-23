using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate.Xlsx;
using XlsxCheck.Dax;
using XlsxCheck.Excel;

namespace XlsxCheck.Cube;

/// <summary>
/// Puts questions about cubes to Excel: the engine writes the workbook with the model and the formulas, Excel opens it; MDX goes through the
/// connection a program has to the model, and the cells tell what they show when all of them are calculated.
/// </summary>
[SupportedOSPlatform("windows")]
static class CubeExcel
{
    const int OpenXmlWorkbook = 51, StillAsking = unchecked((int)0x800A07FB), CalculationAutomatic = -4105, CalculationManual = -4135;

    /// <summary>Tables of so many rows are kept whole; of longer ones the number of rows is told.</summary>
    const int Longest = 400;

    static readonly TimeSpan Turn = TimeSpan.FromSeconds(150);

    /// <summary>Asks what has no answer yet; with <paramref name="redo"/> all of it.</summary>
    public static int Ask(List<CubeQuestions> files, bool redo)
    {
        var work = new Queue<Job>();
        foreach (var file in files)
        {
            var book = CubeBook.Read(file.Model);
            var answers = redo ? [] : file.Load(book.Hash);
            var open = file.Questions.Where(q => !answers.ContainsKey(q.Text)).ToArray();
            if (Array.Exists(open, q => q.Asked != CubeAsked.Cell))
                work.Enqueue(new(file, book, answers, [.. open.Where(q => q.Asked != CubeAsked.Cell)]));
            // Of cells each group has a workbook of its own: one formula that Excel does not come back from does not take all others with it.
            foreach (var group in open.Where(q => q.Asked == CubeAsked.Cell).Chunk(100))
                work.Enqueue(new(file, book, answers, group));
        }
        Console.WriteLine($"{work.Sum(w => w.Questions.Length)} questions in {work.Count} jobs");
        while (work.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            try
            {
                var clock = Stopwatch.StartNew();
                using var session = new ExcelSession();
                do
                {
                    var job = work.Dequeue();
                    var cells = job.Questions[0].Asked == CubeAsked.Cell;
                    session.StepLimit = TimeSpan.FromSeconds(cells ? 90 : 240);
                    var began = clock.Elapsed;
                    try
                    {
                        session.Step(() =>
                        {
                            if (cells)
                                Cells(session, job);
                            else
                                Queries(session, job);
                            return 0;
                        });
                    }
                    catch (Exception e) when (e is COMException or TimeoutException or System.Reflection.TargetInvocationException)
                    {
                        Console.WriteLine($"  {job.File.Name}: {(e.InnerException ?? e).Message.ReplaceLineEndings(" ")}");
                        if (cells && job.Questions.Length > 1)
                        {
                            foreach (var half in job.Questions.Chunk((job.Questions.Length + 1) / 2))
                                work.Enqueue(job with { Questions = half });
                        }
                    }
                    job.File.Save(session.Version, job.Book.Hash, job.Answers);
                    Console.WriteLine($"  {job.File.Name} {(cells ? job.Questions[0].Cell + " … " + job.Questions[^1].Cell : "")}: {job.Questions.Count(q => job.Answers.ContainsKey(q.Text))} of {job.Questions.Length} ({(clock.Elapsed - began).TotalSeconds:F0} s)");
                }
                while (work.Count > 0 && clock.Elapsed < Turn && !session.Broken);
            }
            finally
            {
                turn.Release();
            }
        }
        return 0;
    }

    /// <summary>What one workbook answers in one go.</summary>
    sealed record Job(CubeQuestions File, CubeBook Book, Dictionary<string, string> Answers, CubeQuestion[] Questions);

    static void Queries(ExcelSession session, Job job)
    {
        dynamic made = session.Open(job.Book.Workbook());
        try
        {
            made.Model.Initialize();
            dynamic connection = made.Model.DataModelConnection.ModelConnection.ADOConnection;
            foreach (var question in job.Questions)
            {
                try
                {
                    job.Answers[question.Text] = Table(connection, question.Query, question.Asked != CubeAsked.Query);
                }
                catch (Exception e) when (DaxExcel.IsRefused(e) || e is ArgumentException or OutOfMemoryException)
                {
                    job.Answers[question.Text] = "error";
                }
            }
        }
        finally
        {
            ExcelSession.Close(made);
        }
    }

    /// <summary>What cells show whose formulas the engine wrote into a workbook with the model.</summary>
    static void Cells(ExcelSession session, Job job)
    {
        // The formulas asked for and those their cells need.
        var all = job.File.Questions.Where(q => q.Asked == CubeAsked.Cell).ToList();
        var needed = new List<CubeQuestion>(job.Questions);
        for (var i = 0; i < needed.Count; i++)
        {
            var places = PlacesIn(needed[i].What);
            needed.AddRange(all.Where(q => !needed.Contains(q) && places.Any(p => p.Intersects(RangeRef.Parse(q.Cell)))));
        }
        var path = job.Book.Workbook($"{job.File.Name}-{job.Questions[0].Cell.Replace(':', '_')}", needed);
        dynamic made = session.Open(path);
        try
        {
            made.Model.Initialize();
            object sheet = made.Worksheets[1];
            // Cube functions ask for their values while Excel goes on. In manual mode it never gets them: a call that calculates everything does not
            // come back, and one that waits for the values has nothing to wait for. So it calculates by itself here, and then waits.
            session.Application.Calculation = CalculationAutomatic;
            Patient(() => { session.Application.CalculateUntilAsyncQueriesDone(); return 0; });
            if (Value2(sheet, CubeBook.Control) is not 2.0)
                throw new TimeoutException("Excel has not calculated the workbook.");
            var clock = Stopwatch.StartNew();
            CubeQuestion[] left = job.Questions;
            while (clock.Elapsed < TimeSpan.FromSeconds(10) && (left = [.. left.Where(q => Patient(() => Value2(sheet, q.Cell)) is StillAsking)]).Length > 0)
                Thread.Sleep(200);
            foreach (var question in job.Questions)
            {
                job.Answers[question.Text] = Patient(() =>
                {
                    dynamic cell = ExcelSession.Get(sheet, "Range", question.Cell)!;
                    if (question.Cell.Contains(':'))
                        cell = ExcelSession.Get((object)cell, "Cells", 1, 1)!;
                    return $"{Cell((object?)cell.Value2)}  «{(string)cell.Text}»  {ExcelSession.Get((object)cell, "NumberFormat")}";
                });
            }
            made.SaveAs(Path.ChangeExtension(path, null) + "-excel.xlsx", OpenXmlWorkbook);
        }
        finally
        {
            if (!session.Broken)
                session.Application.Calculation = CalculationManual;
            ExcelSession.Close(made);
        }
    }

    /// <summary>The cells a formula names outside of its texts.</summary>
    static List<RangeRef> PlacesIn(string formula) =>
        [.. System.Text.RegularExpressions.Regex.Matches(System.Text.RegularExpressions.Regex.Replace(formula, "\"[^\"]*\"", "\"\""), @"\b[A-Z]{1,2}[0-9]{1,3}(:[A-Z]{1,2}[0-9]{1,3})?\b").Select(m => RangeRef.Parse(m.Value))];

    static object? Value2(object sheet, string cell) => ExcelSession.Get(ExcelSession.Get(sheet, "Range", cell)!, "Value2");

    /// <summary>Does something as often as it takes until Excel has time for it.</summary>
    static T Patient<T>(Func<T> work)
    {
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                return work();
            }
            catch (Exception e) when (attempt < 200 && (ExcelSession.IsBusy(e) || (e.InnerException ?? e).HResult == unchecked((int)0x800AC472)))
            {
                Thread.Sleep(200);
            }
        }
    }

    static string Cell(object? value) => value switch
    {
        null => "~",
        string text => DaxAnswer.Text(text),
        bool logical => logical ? "TRUE" : "FALSE",
        double number => DaxAnswer.Number(number),
        // xlErrNA is 2042, and so on: the number of the error behind 2000.
        int error => ((CellError)((error & 0xFFFF) - 2000)).Text(),
        _ => value.ToString() ?? "~",
    };

    static string Table(dynamic connection, string query, bool single)
    {
        dynamic records = connection.Execute(query);
        try
        {
            var count = (int)records.Fields.Count;
            var columns = new List<string>(count);
            for (var i = 0; i < count; i++)
                columns.Add((string)records.Fields[i].Name);
            var rows = new List<string[]>();
            var total = 0;
            if (!(bool)records.EOF)
            {
                var values = (object[,])records.GetRows();
                var (field, row) = (values.GetLowerBound(0), values.GetLowerBound(1));
                total = values.GetLength(1);
                for (var r = 0; r < Math.Min(total, Longest); r++)
                {
                    var cells = new string[count];
                    for (var i = 0; i < count; i++)
                        cells[i] = Value(values[field + i, row + r]);
                    rows.Add(cells);
                }
            }
            if (single && total == 1 && count == 1)
                return rows[0][0];
            return CubeAnswer.Table(columns, rows, total);
        }
        finally
        {
            records.Close();
        }
    }

    static string Value(object? value) => value switch
    {
        null or DBNull => "~",
        string text => DaxAnswer.Text(text),
        bool logical => logical ? "TRUE" : "FALSE",
        double number => "d" + DaxAnswer.Number(number),
        float number => "d" + DaxAnswer.Number(number),
        decimal money => "$" + money.ToString("0.####", CultureInfo.InvariantCulture),
        DateTime date => "t" + DaxAnswer.Date(date),
        int error when (uint)error >= 0x800A0000 && (uint)error < 0x800B0000 => "error",
        IFormattable number => "w" + number.ToString(null, CultureInfo.InvariantCulture),
        _ => value.ToString() ?? "~",
    };
}
