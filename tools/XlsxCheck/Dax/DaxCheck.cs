using System.Diagnostics;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Dax;
using XlsxCheck.Checks;

namespace XlsxCheck.Dax;

/// <summary>Holds the engine's answers to questions in DAX against Excel's.</summary>
public static class DaxCheck
{
    enum Verdict
    {
        Same,

        /// <summary>Other in the last digits of a number, or in the order of texts that are put together in no order.</summary>
        Close,

        /// <summary>The engine knows something of the language that the one in Excel does not.</summary>
        Newer,
        Other,
    }

    /// <param name="twice">Whether every question is also calculated in other ways (<see cref="Ways"/>), which has to give the same.</param>
    public static int Run(List<DaxQuestions> files, bool list, bool twice)
    {
        var (books, models) = (new Dictionary<string, DaxBook>(), new Dictionary<string, DataModel>());
        var totals = new int[4];
        var lines = new Dictionary<string, string>(StringComparer.Ordinal);
        var watch = Stopwatch.StartNew();
        var apart = 0;
        foreach (var file in files)
        {
            if (!books.TryGetValue(file.Model, out var book))
            {
                books[file.Model] = book = DaxBook.Read(file.Model);
                models[file.Model] = book.Build();
            }
            var (answers, model, name) = (file.Load(book.Hash), models[file.Model], Path.GetFileNameWithoutExtension(file.Path));
            var (counts, open) = (new int[4], 0);
            foreach (var question in file.Questions)
            {
                var key = DaxQuestions.Key(question);
                if (!answers.TryGetValue(key, out var wanted))
                {
                    open++;
                    continue;
                }
                var got = Ask(model, question, out var newer, out var reason);
                foreach (var (way, options) in twice ? Ways : [])
                {
                    if (Ask(model, question, out _, out var other, options) is var single && Same(single, got))
                        continue;
                    apart++;
                    var (one, all) = Difference(single, got);
                    Console.WriteLine($"{name} {question.Line}: {Shortened(question.Text)}\n    {way} {Shortened(one)}   {other}\n    at once    {Shortened(all)}   {reason}");
                }
                var verdict = Compare(question, wanted, got);
                if (verdict == Verdict.Other && newer && wanted.StartsWith("error", StringComparison.Ordinal))
                    verdict = Verdict.Newer;
                counts[(int)verdict]++;
                lines[$"{name}: {key}"] = verdict == Verdict.Other ? $"otherwise {Shortened(got)}" : "ok";
                if (list && verdict == Verdict.Other)
                {
                    var (excel, engine) = Difference(wanted, got);
                    Console.WriteLine($"{name} {question.Line}: {Shortened(question.Text)}\n    Excel  {Shortened(excel)}\n    engine {Shortened(engine)}{(reason.Length > 0 ? "   " + reason : "")}");
                }
            }
            for (var i = 0; i < counts.Length; i++)
                totals[i] += counts[i];
            Console.WriteLine($"{name}: {counts[0] + counts[1]} of {counts.Sum() - counts[2]} as Excel, {counts[1]} of them close, {counts[3]} otherwise"
                + (counts[2] > 0 ? $"; {counts[2]} newer than Excel's engine" : "") + (open > 0 ? $"; {open} not asked yet" : ""));
        }
        Console.WriteLine($"DAX: {totals[0] + totals[1]} of {totals.Sum() - totals[2]} as Excel, {totals[1]} of them close, {totals[3]} otherwise; {totals[2]} newer than Excel's engine ({watch.ElapsedMilliseconds} ms)");
        if (twice)
            Console.WriteLine($"{apart} otherwise where each row and cell is calculated by itself, or a few cells at a time");
        else
            Baseline.Update("dax", lines);
        return totals[3] == 0 && apart == 0 ? 0 : 2;
    }

    /// <summary>The year the questions were asked in: a date without one is of that.</summary>
    static readonly DateTime asked = new(2026, 12, 20, 12, 0, 0);

    /// <summary>Other ways to calculate that have to give the same: one row and one cell after the other, and the cells of a grouping some at a time.</summary>
    internal static readonly (string Name, DaxOptions Options)[] Ways = [("one by one", new() { OneByOne = true, UserName = User, Now = asked }), ("few cells ", new() { MostCells = 4, UserName = User, Now = asked })];

    /// <summary>Who asks: Excel's user has a name too.</summary>
    const string User = "somebody";

    /// <summary>Whether two results are the same but for the order of their rows.</summary>
    internal static bool Same(string one, string other)
    {
        if (one == other)
            return true;
        if (!one.StartsWith('{') || !other.StartsWith('{'))
            return false;
        var (a, b) = (DaxAnswer.Parse(one), DaxAnswer.Parse(other));
        return a.Columns.SequenceEqual(b.Columns) && a.Rows.Select(r => string.Join("; ", r)).Order(StringComparer.Ordinal).SequenceEqual(b.Rows.Select(r => string.Join("; ", r)).Order(StringComparer.Ordinal));
    }

    static string Shortened(string text) => text.Length <= 480 ? text : text[..480] + "…";

    /// <summary>Of two tables with the same columns the rows that only one of them has.</summary>
    static (string Excel, string Engine) Difference(string wanted, string got)
    {
        if (!wanted.StartsWith('{') || !got.StartsWith('{'))
            return (wanted, got);
        var (a, b) = (DaxAnswer.Parse(wanted), DaxAnswer.Parse(got));
        if (!a.Columns.SequenceEqual(b.Columns))
            return (wanted, got);
        return ($"{a.Count} rows, only here {Only(a.Rows, b.Rows)}", $"{b.Count} rows, only here {Only(b.Rows, a.Rows)}");

        static string Only(List<string[]> rows, List<string[]> others)
        {
            var left = others.GroupBy(r => string.Join("; ", r)).ToDictionary(g => g.Key, g => g.Count());
            return string.Join(" | ", rows.Select(r => string.Join("; ", r)).Where(r => !(left.TryGetValue(r, out var n) && n > 0 && (left[r] = n - 1) >= 0)));
        }
    }

    static string Ask(DataModel model, DaxQuestion question, out bool newer, out string reason, DaxOptions? options = null)
    {
        reason = "";
        try
        {
            var table = model.Evaluate(question.Query, null, options ?? new DaxOptions { UserName = User, Now = asked });
            newer = FreeSlate.Xlsx.Model.Dax.Query.WasNewer;
            return Line(table, question.Scalar);
        }
        catch (DaxException e)
        {
            newer = FreeSlate.Xlsx.Model.Dax.Query.WasNewer;
            reason = $"({e.Error}: {e.Message}{(e.Object != null ? " in " + e.Object : "")} at {e.Position})";
            return e.Error switch { DaxError.Value => "error value", DaxError.Missing => "error missing", DaxError.Limit => "error limit", _ => "error formula" };
        }
        catch (Exception e) when (e is not (OutOfMemoryException or OperationCanceledException))
        {
            newer = false;
            reason = e.ToString().ReplaceLineEndings(" ");
            return "error " + e.GetType().Name;
        }
    }

    /// <summary>A table as <see cref="DaxExcel"/> writes the answers.</summary>
    public static string Line(DaxTable table, bool scalar)
    {
        var columns = table.Columns.Select(c => $"{c.Name}:{DaxAnswer.TypeName(c.Type)}").ToList();
        var rows = new List<string[]>();
        for (var r = 0; r < Math.Min(table.Rows, scalar ? 1 : int.MaxValue); r++)
            rows.Add([.. table.Columns.Select((c, i) => DaxAnswer.Value(Whole(table[r, i]), c.Type == null))]);
        return DaxAnswer.Line(scalar, columns, rows, table.Rows);
    }

    /// <summary>Half of a character of two units is lost on the way through Excel's answers: it is a question mark there.</summary>
    static ModelValue Whole(ModelValue value)
    {
        if (value.IsBlank || value.Type != ModelType.Text || !value.Text.Any(char.IsSurrogate))
            return value;
        var text = new StringBuilder();
        foreach (var rune in value.Text.EnumerateRunes())
            text.Append(rune);
        return ModelValue.Of(text.ToString());
    }

    static Verdict Compare(DaxQuestion question, string wanted, string got)
    {
        if (wanted == got)
            return Verdict.Same;
        if (wanted.StartsWith("error", StringComparison.Ordinal) || got.StartsWith("error", StringComparison.Ordinal))
        {
            // Of a table the kind of error cannot be asked for: Excel does not calculate the columns that nothing reads.
            return (wanted == "error" || !question.Scalar) && wanted.StartsWith("error", StringComparison.Ordinal) && got.StartsWith("error", StringComparison.Ordinal) ? Verdict.Same : Verdict.Other;
        }
        var (a, b) = (DaxAnswer.Parse(wanted), DaxAnswer.Parse(got));
        if (a.Count != b.Count || !a.Columns.SequenceEqual(b.Columns))
            return Verdict.Other;
        // Without an order the rows come as the engine finds them.
        var (first, second) = (a.Rows, b.Rows);
        var loose = IsLoose(question);
        if (!question.Ordered)
        {
            var left = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var row in second)
                left[string.Join(';', row)] = left.GetValueOrDefault(string.Join(';', row)) + 1;
            var missing = new List<string[]>();
            foreach (var row in first)
            {
                var text = string.Join(';', row);
                if (left.GetValueOrDefault(text) > 0)
                    left[text]--;
                else
                    missing.Add(row);
            }
            if (missing.Count == 0)
                return Verdict.Same;
            // Those that are not there to the last digit, beside those nearest to them.
            var rest = second.Where(r => left.GetValueOrDefault(string.Join(';', r)) is var n && n > 0 && (left[string.Join(';', r)] = n - 1) >= 0).ToList();
            foreach (var row in missing)
            {
                var near = rest.FindIndex(r => Near(row, r, loose));
                if (near < 0)
                    return Verdict.Other;
                rest.RemoveAt(near);
            }
            return Verdict.Close;
        }
        var worst = Verdict.Same;
        for (var i = 0; i < Math.Min(first.Count, second.Count); i++)
        {
            if (first[i].SequenceEqual(second[i]))
                continue;
            if (!Near(first[i], second[i], loose))
                return Verdict.Other;
            worst = Verdict.Close;
        }
        return worst;
    }

    /// <summary>Whether texts may have their pieces in any order: a CONCATENATEX that asks for none puts them together as it finds the rows.</summary>
    static bool IsLoose(DaxQuestion question)
    {
        try
        {
            return DaxParser.Query(question.Query).All().Any(s => s is CallSyntax { Arguments.Length: < 4, Name: var name } && name.Equals("CONCATENATEX", StringComparison.OrdinalIgnoreCase));
        }
        catch (DaxException)
        {
            return false;
        }
    }

    static bool Near(string[] a, string[] b, bool loose) => a.Length == b.Length && a.Zip(b).All(p => p.First == p.Second || Near(p.First, p.Second, loose));

    static bool Near(string a, string b, bool loose)
    {
        if (a.Length > 2 && a[0] == '"' && b.Length == a.Length && b[0] == '"')
            return loose && a.Order().SequenceEqual(b.Order());
        var letter = a.Length > 0 && b.Length > 0 && a[0] == b[0] && a[0] is 'd' or 'w';
        return double.TryParse(letter ? a[1..] : a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(letter ? b[1..] : b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y)
            && Math.Abs(x - y) <= 4e-15 * Math.Max(Math.Abs(x), Math.Abs(y));
    }
}
