using System.Diagnostics;
using System.Globalization;
using System.Runtime.Versioning;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;

namespace XlsxCheck.Dax;

/// <summary>
/// Puts questions in DAX to Excel: the tables of a model go into it by queries of Power Query, which give their columns the types, the
/// questions through the connection a program has to the model.
/// </summary>
[SupportedOSPlatform("windows")]
public static class DaxExcel
{
    // XlCmdType.xlCmdTableCollection, and how long a turn at Excel may last.
    const int TableCollection = 6;

    // XlFileFormat.xlOpenXMLWorkbook.
    const int OpenXmlWorkbook = 51;
    static readonly TimeSpan Turn = TimeSpan.FromSeconds(150);

    /// <summary>Asks what has no answer yet; with <paramref name="redo"/> all of it.</summary>
    public static int Ask(List<DaxQuestions> files, bool redo)
    {
        var work = new List<(DaxQuestions File, DaxBook Book, Dictionary<string, string> Answers, List<DaxQuestion> Open)>();
        foreach (var file in files)
        {
            var book = DaxBook.Read(file.Model);
            var answers = redo ? [] : file.Load(book.Hash);
            var open = file.Questions.Where(q => !answers.ContainsKey(DaxQuestions.Key(q))).ToList();
            if (open.Count > 0)
                work.Add((file, book, answers, open));
            else if (answers.Count > 0 && File.Exists(file.Answers) && File.ReadLines(file.Answers).Count() != file.Questions.Select(DaxQuestions.Key).Distinct().Count() + 1)
                file.Save(File.ReadLines(file.Answers).First().Split(' ')[2].TrimEnd(','), book.Hash, answers);
        }
        Console.WriteLine($"{work.Sum(w => w.Open.Count)} questions in {work.Count} files");
        foreach (var group in work.GroupBy(w => w.Book.Name))
        {
            var left = group.SelectMany(w => w.Open.Select(q => (w.File, w.Book, w.Answers, Question: q))).ToList();
            var at = 0;
            while (at < left.Count)
            {
                using var turn = new ExcelTurn();
                turn.WaitOne();
                try
                {
                    using var session = new ExcelSession { StepLimit = TimeSpan.FromSeconds(240) };
                    try
                    {
                        at = session.Step(() => Answer(session, left[0].Book, left, at));
                    }
                    finally
                    {
                        // What was answered before something went wrong is kept.
                        foreach (var file in group.Where(f => f.Answers.Count > 0))
                            file.File.Save(session.Version, file.Book.Hash, file.Answers);
                    }
                }
                finally
                {
                    turn.Release();
                }
                Console.WriteLine($"  {group.Key}: {at} of {left.Count}");
            }
        }
        return 0;
    }

    static int Answer(ExcelSession session, DaxBook book, List<(DaxQuestions File, DaxBook Book, Dictionary<string, string> Answers, DaxQuestion Question)> questions, int at)
    {
        var watch = Stopwatch.StartNew();
        // Making the model takes most of a turn; once made it is kept as a workbook, which Excel opens in a few seconds.
        var path = Path.Combine(Repo.Root, "artifacts", "xlsx", "dax", $"{book.Name}-{book.Hash}.xlsx");
        dynamic made;
        if (File.Exists(path))
        {
            made = session.Open(path);
            made.Model.Initialize();
        }
        else
        {
            made = Build(session, book);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            made.SaveAs(path, OpenXmlWorkbook);
        }
        dynamic connection = made.Model.DataModelConnection.ModelConnection.ADOConnection;
        Console.WriteLine($"  {book.Name}: there in {watch.ElapsedMilliseconds} ms");
        while (at < questions.Count && watch.Elapsed < Turn)
        {
            // Several values in one query: most of the time goes into the way to Excel and back.
            var count = 1;
            var head = Head(questions[at].Question);
            while (count < Together && at + count < questions.Count && head != null && Head(questions[at + count].Question) == head)
                count++;
            Several(at, count, head);
            at += count;
        }
        ExcelSession.Close(made);
        return at;

        void Several(int first, int count, string? head)
        {
            if (count == 1)
            {
                var (_, _, answers, question) = questions[first];
                answers[DaxQuestions.Key(question)] = One(connection, question);
                return;
            }
            try
            {
                var asked = questions.GetRange(first, count);
                var query = head + "EVALUATE ROW(" + string.Join(", ", asked.Select((q, i) => $"\"v{i}\", {q.Question.Query[(head!.Length + "EVALUATE ROW(\"v\", ".Length)..^1]}")) + ")";
                var found = (string[])Values(connection, query);
                for (var i = 0; i < count; i++)
                    asked[i].Answers[DaxQuestions.Key(asked[i].Question)] = found[i];
            }
            catch (Exception e) when (IsRefused(e) || e is ArgumentException)
            {
                // One of them is an error, and with it all: half of them, and the other half.
                Several(first, count / 2, head);
                Several(first + count / 2, count - count / 2, head);
            }
        }
    }

    const int Together = 12;

    /// <summary>What stands before EVALUATE in a question for one value; null for others, which are asked alone.</summary>
    static string? Head(DaxQuestion question)
    {
        if (!question.Scalar)
            return null;
        var evaluate = question.Query.LastIndexOf("EVALUATE ROW(\"v\", ", StringComparison.Ordinal);
        return evaluate < 0 ? null : question.Query[..evaluate];
    }

    static string[] Values(dynamic connection, string query)
    {
        dynamic records = connection.Execute(query);
        try
        {
            var values = (object[,])records.GetRows();
            var (field, row) = (values.GetLowerBound(0), values.GetLowerBound(1));
            var found = new string[values.GetLength(0)];
            for (var i = 0; i < found.Length; i++)
            {
                var type = (int)records.Fields[i].Type;
                found[i] = TypeName(type) + " " + Value(values[field + i, row], type);
            }
            return found;
        }
        finally
        {
            records.Close();
        }
    }

    static string One(dynamic connection, DaxQuestion question)
    {
        try
        {
            return Table(connection, question.Query, question.Scalar);
        }
        catch (ArgumentException) when (question.Scalar)
        {
            // A day before the year 100 or after 9999, which a program cannot take as a date: its number.
            var asked = question.Query[(question.Query.LastIndexOf("EVALUATE ", StringComparison.Ordinal) + 9)..];
            var days = Table(connection, $"{question.Query[..^asked.Length]}ROW(\"v\", 1.0 * ({asked["ROW(\"v\", ".Length..^1]}\n))", true);
            return days.Replace("decimal ", "date days", StringComparison.Ordinal);
        }
        catch (ArgumentException)
        {
            return "unreadable";
        }
        catch (Exception e) when (IsRefused(e))
        {
            if (question.Text.StartsWith('!'))
                return "error";
            // Whether the formula is wrong or only its values are: ISERROR answers the latter.
            var evaluate = question.Query.LastIndexOf("EVALUATE ", StringComparison.Ordinal);
            var asked = question.Query[(evaluate + 9)..];
            var test = question.Scalar ? asked["ROW(\"v\", ".Length..^1] : null;
            var order = asked.IndexOf("ORDER BY", StringComparison.OrdinalIgnoreCase);
            test ??= $"COUNTROWS({(order < 0 ? asked : asked[..order])}\n)";
            try
            {
                Table(connection, question.Query[..evaluate] + $"EVALUATE ROW(\"v\", ISERROR({test}\n))", true);
                return "error value";
            }
            catch (Exception f) when (IsRefused(f))
            {
                return "error formula";
            }
        }
    }

    /// <summary>Whether Excel answered with an error; otherwise it is gone, as after DETAILROWS of a measure without such rows.</summary>
    internal static bool IsRefused(Exception e)
    {
        while (e is System.Reflection.TargetInvocationException { InnerException: { } inner })
            e = inner;
        // RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED, RPC_E_DISCONNECTED.
        return e is System.Runtime.InteropServices.COMException && (uint)e.HResult is not (0x800706BA or 0x800706BE or 0x80010108);
    }

    static dynamic Build(ExcelSession session, DaxBook book)
    {
        dynamic made = session.Application.Workbooks.Add();
        made.Queries.FastCombine = true;
        foreach (var table in book.Tables)
        {
            made.Queries.Add(table.Name, DaxBook.Mashup(table));
            made.Connections.Add2("Query - " + table.Name, "", $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=\"{table.Name}\";Extended Properties=\"\"",
                "\"" + table.Name + "\"", TableCollection, true, false);
        }
        dynamic model = made.Model;
        dynamic Column(string table, string column) => model.ModelTables[table].ModelTableColumns[column];
        // Those that are not active first: a second one between two tables cannot be added beside an active one, as every new one is.
        foreach (var (fromTable, from, toTable, to, active) in book.Relationships.OrderBy(r => r.Active))
        {
            for (var attempt = 1; ; attempt++)
            {
                try
                {
                    dynamic relationship = model.ModelRelationships.Add(Column(fromTable, from), Column(toTable, to));
                    if ((bool)relationship.Active != active)
                        relationship.Active = active;
                    break;
                }
                catch (System.Runtime.InteropServices.COMException e) when (attempt < 4)
                {
                    // The model is at times still busy with what was loaded before.
                    Console.WriteLine($"  {fromTable}[{from}] -> {toTable}[{to}]: {e.Message.ReplaceLineEndings(" ")}");
                    Thread.Sleep(2000);
                }
            }
        }
        foreach (var (table, name, formula) in book.Measures)
            model.ModelMeasures.Add(name, model.ModelTables[table], formula, model.ModelFormatGeneral, "");
        return made;
    }

    static string Table(dynamic connection, string query, bool scalar)
    {
        dynamic records = connection.Execute(query);
        try
        {
            var count = (int)records.Fields.Count;
            var (columns, types) = (new List<string>(count), new int[count]);
            for (var i = 0; i < count; i++)
            {
                dynamic field = records.Fields[i];
                types[i] = (int)field.Type;
                columns.Add($"{(string)field.Name}:{TypeName(types[i])}");
            }
            var rows = new List<string[]>();
            var total = 0;
            if (!(bool)records.EOF)
            {
                var values = (object[,])records.GetRows();
                var (field, row) = (values.GetLowerBound(0), values.GetLowerBound(1));
                total = values.GetLength(1);
                for (var r = 0; r < Math.Min(total, DaxAnswer.Longest); r++)
                {
                    var cells = new string[count];
                    for (var i = 0; i < count; i++)
                        cells[i] = Value(values[field + i, row + r], types[i]);
                    rows.Add(cells);
                }
            }
            return DaxAnswer.Line(scalar, columns, rows, total);
        }
        finally
        {
            records.Close();
        }
    }

    // ADO's DataTypeEnum.
    static string TypeName(int type) => type switch
    {
        2 or 3 or 16 or 17 or 18 or 19 or 20 or 21 => "whole",
        4 or 5 => "decimal",
        6 => "currency",
        7 or 133 or 134 or 135 => "date",
        8 or 129 or 130 or 200 or 201 or 202 or 203 => "text",
        11 => "logical",
        12 => "variant",
        128 or 204 or 205 => "binary",
        _ => "type" + type.ToString(CultureInfo.InvariantCulture),
    };

    static string Value(object? value, int type)
    {
        var variant = type == 12;
        return value switch
        {
            null or DBNull => "~",
            string text => DaxAnswer.Text(text),
            bool logical => logical ? "TRUE" : "FALSE",
            double number => (variant ? "d" : "") + DaxAnswer.Number(number),
            float number => (variant ? "d" : "") + DaxAnswer.Number(number),
            // Whole numbers of 64 bits and amounts of money both come as decimals.
            decimal number => (variant ? "w" : "") + number.ToString(CultureInfo.InvariantCulture),
            DateTime date => (variant ? "t" : "") + DaxAnswer.Date(date),
            byte[] bytes => "#" + Convert.ToHexString(bytes),
            IFormattable number => (variant ? "w" : "") + number.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? "~",
        };
    }
}
