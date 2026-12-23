using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;
using XlsxCheck.Excel;

namespace XlsxCheck.Tokens;

/// <summary>
/// Questions to Excel about the tokens of formulas (tests/corpus/xlsx/questions/tokens): Excel opens workbooks with
/// them, saves them as .xlsb and .xls, and the tokens found there are kept beside each question. The engine is held
/// against them without Excel, through the same tables the writers of the formats use.
/// </summary>
static class TokenAsk
{
    static string Folder => Path.Combine(Repo.Corpus, "questions", "tokens");

    static IEnumerable<string> Files(List<string> names) => Directory.GetFiles(Folder, "*.tsv").Order(StringComparer.Ordinal)
        .Where(f => names.Count == 0 || names.Any(n => Path.GetFileName(f).Contains(n, StringComparison.OrdinalIgnoreCase)));

    // ----------------------------------------------------------------------------------------------------------------
    // Asking

    public static void Ask(List<string> names, bool all)
    {
        var folder = Path.Combine(Repo.Root, "artifacts", "token-questions");
        Directory.CreateDirectory(folder);
        foreach (var file in Files(names))
        {
            var questions = TokenQuestion.Load(file);
            var work = new Queue<List<TokenQuestion>>();
            foreach (var group in questions.Where(q => all || q.Xlsb == null).GroupBy(q => q.Group))
            {
                // Those of a workbook stand in different rows: a file keeps the rows of its questions.
                foreach (var part in group.GroupBy(q => questions.Where(o => o.Group == group.Key).TakeWhile(o => o != q).Count() / TokenQuestion.Rows))
                    work.Enqueue([.. part]);
            }
            var asked = work.Sum(w => w.Count);
            while (work.Count > 0)
            {
                using var turn = new ExcelTurn();
                turn.WaitOne();
                var time = Stopwatch.StartNew();
                ExcelSession? excel = null;
                try
                {
                    while (work.Count > 0 && time.Elapsed < TimeSpan.FromMinutes(3))
                    {
                        var part = work.Dequeue();
                        excel ??= new ExcelSession();
                        if (Answer(ref excel, part, folder))
                            continue;
                        if (part.Count == 1)
                            part[0].Xlsb = part[0].Xls = "refused";
                        else
                        {
                            work.Enqueue(part[..(part.Count / 2)]);
                            work.Enqueue(part[(part.Count / 2)..]);
                        }
                    }
                }
                finally
                {
                    excel?.Dispose();
                }
            }
            var heads = File.ReadAllLines(file).TakeWhile(l => l.StartsWith('#'));
            File.WriteAllLines(file, heads.Concat(questions.Select(q => q.Line)));
            Console.WriteLine($"{Path.GetFileName(file)}: {asked} of {questions.Count} questions asked");
        }
    }

    /// <summary>Has Excel save a workbook with questions in both formats and reads its tokens; false where it does not take the workbook as it is.</summary>
    static bool Answer(ref ExcelSession? excel, List<TokenQuestion> questions, string folder)
    {
        var source = Path.Combine(folder, "questions.xlsx");
        File.WriteAllBytes(source, TokenBook.Write(questions));
        var saved = new[] { TokenFormat.Xlsb, TokenFormat.Xls }.Select(f => (Format: f, Path: Path.Combine(folder, f == TokenFormat.Xlsb ? "answers.xlsb" : "answers.xls"))).ToList();
        foreach (var (_, path) in saved)
            File.Delete(path);
        var session = excel!;
        try
        {
            var taken = session.Step(() =>
            {
                dynamic book = session.Open(source);
                try
                {
                    if (XlsbTruth.Repaired((string)book.Windows[1].Caption))
                        return false;
                    foreach (var (format, path) in saved)
                        ExcelSession.Call((object)book, "SaveAs", [("Filename", path), ("FileFormat", (object)(format == TokenFormat.Xlsb ? 50 : 56))]);
                    return true;
                }
                finally
                {
                    ExcelSession.Close(book);
                }
            });
            if (!taken)
                return false;
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            if (session.Broken)
                excel = null;
            else
                session.CloseAll();
            return false;
        }
        foreach (var (format, path) in saved)
        {
            var bytes = File.ReadAllBytes(path);
            var (tables, formulas) = format == TokenFormat.Xlsb ? TokenCheck.ReadXlsb(bytes) : TokenCheck.ReadXls(bytes);
            foreach (var question in questions)
            {
                var found = question.Group == "name"
                    ? formulas.Where(f => f.Where == "name " + TokenBook.NameOf(question))
                    : formulas.Where(f => f.Sheet == 0 && f.Row == question.Row && f.Column == 3 && f.Place != TokenPlace.Name && (question.Place != TokenPlace.Shared || f.Place == TokenPlace.Shared));
                var text = string.Join(" ; ", found.Select(f => Listed(f.Tokens, f.Extra, format, tables, question)));
                if (text.Length == 0)
                    text = "-";
                if (format == TokenFormat.Xlsb)
                    question.Xlsb = text;
                else
                    question.Xls = text;
            }
        }
        return true;
    }

    static string Listed(byte[] tokens, byte[] extra, TokenFormat format, FileNames tables, TokenQuestion question)
    {
        var (plain, more) = TokenList.Plain(tokens, extra, format);
        return TokenList.Text(plain, more, format, tables, question.Place switch
        {
            TokenPlace.Cell or TokenPlace.Array => null,
            TokenPlace.Name => (0, 0),
            _ => (question.Row, 3),
        }).Replace("\n", "\\n");
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The engine's answers

    /// <summary>Writes every question's formula with the engine and says how often the tokens are Excel's, and which are not.</summary>
    public static (int Same, List<string> Other) Hold(List<string> names)
    {
        var same = 0;
        var other = new List<string>();
        foreach (var file in Files(names))
        {
            using var book = Workbook.Open(TokenBook.Write([]));
            foreach (var format in new[] { TokenFormat.Xlsb, TokenFormat.Xls })
            {
                var tables = new FormulaTables(book, format);
                var writer = new TokenWriter(format, tables);
                foreach (var question in TokenQuestion.Load(file))
                {
                    var wanted = format == TokenFormat.Xlsb ? question.Xlsb : question.Xls;
                    if (wanted is null or "-" or "refused")
                        continue;
                    var got = Written(question);
                    if (got == wanted)
                        same++;
                    else
                        other.Add($"{question.Kind} {question.Formula.Replace("\n", "\\n")} ({format})\n      Excel  {wanted}\n      engine {got}");
                }

                string Written(TokenQuestion question)
                {
                    // A sheet's own name sees the workbook's names in its formula, not the sheet's (measured).
                    tables.Stand(question.Place == TokenPlace.Name ? null : book.Sheets[0]);
                    var (row, column) = question.Place == TokenPlace.Name ? (0, 0) : (question.Row, 3);
                    // Excel's reader of .xlsx passes over the blanks a formula begins with.
                    var formula = FormulaParser.TryParse(question.Formula.TrimStart(' ', '\n'), row, column);
                    if (formula == null)
                        return "no formula";
                    if (!writer.Write(formula, row, column, question.Place))
                        return "not written: " + writer.Problem;
                    // The record of a shared formula has no room for what stands behind the tokens in .xls.
                    var extra = question.Place == TokenPlace.Shared && format == TokenFormat.Xls ? [] : writer.Extra.ToArray();
                    var text = Listed(writer.Tokens.ToArray(), extra, format, Names(tables, book), question);
                    return question.Kind == "dvwhole" ? text + " ; i1" : text;
                }
            }
        }
        return (same, other);
    }

    static FileNames Names(FormulaTables tables, Workbook book)
    {
        var names = new FileNames { Sheets = [.. book.Sheets.Select(s => s.Name)], Places = tables.Places };
        foreach (var link in tables.Links)
        {
            names.Links.Add(new FileNames.Link
            {
                Kind = link.Kind switch { FormulaTables.LinkKind.Own => FileNames.Kind.Own, FormulaTables.LinkKind.AddIn => FileNames.Kind.AddIn, _ => FileNames.Kind.Other },
                Number = link.Number, Sheets = link.Sheets, Names = link.Names,
            });
        }
        names.Names.AddRange(tables.Names.Select(n => (n.Name, n.Scope)));
        return names;
    }
}

/// <summary>The tokens of the formulas Excel was asked about.</summary>
sealed class TokenSteps : SmallSteps
{
    public override string Name => "tokens";

    public override void Run(string folder)
    {
        var (same, other) = TokenAsk.Hold([]);
        Is("formulas with other tokens than Excel's", 0, other.Count);
        Is("formulas with Excel's tokens", true, same > 7000);
        foreach (var line in other.Take(5))
            Console.WriteLine("      " + line);
    }
}
