using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// Other names for everything in a model: each question becomes a formula of the model, all tables, columns and measures get names that are hard to
/// write, and every formula has to give what it gave; then they get their names back.
/// </summary>
public static class DaxRename
{
    public static int Run(List<DaxQuestions> files)
    {
        var (asked, apart, restored) = (0, 0, 0);
        foreach (var group in files.GroupBy(f => f.Model))
        {
            var model = DaxBook.Read(group.Key).Build();
            var (home, names) = (model.Tables[0], model.Tables.Select(t => (Table: t, t.Name, Columns: t.Columns.Select(c => (Column: c, c.Name)).ToArray(), Measures: t.Measures.Select(m => (Measure: m, m.Name)).ToArray())).ToArray());
            var made = new List<(string Where, string Text, Func<string> Formula, bool IsTable, string Before)>();
            foreach (var file in group)
            {
                foreach (var question in file.Questions)
                {
                    // Those with definitions of their own are no formulas.
                    if (question.Text[0] is not ('=' or '?') || question.Ordered)
                        continue;
                    var text = question.Text[1..].Trim();
                    // What says how things are called says something else then.
                    if (Array.Exists(Names, n => text.Contains(n, StringComparison.OrdinalIgnoreCase)))
                        continue;
                    var before = Ask(model, text, question.Text[0] == '?');
                    if (before.StartsWith("error", StringComparison.Ordinal))
                        continue;
                    var where = $"{Path.GetFileNameWithoutExtension(file.Path)} {question.Line}";
                    if (question.Text[0] == '=')
                    {
                        var measure = home.AddMeasure($"Asked {made.Count}", text);
                        made.Add((where, text, () => measure.Formula, false, before));
                    }
                    else
                    {
                        var table = model.AddTable($"Asked {made.Count}");
                        table.Formula = text;
                        made.Add((where, text, () => table.Formula, true, before));
                    }
                }
            }
            foreach (var (table, name, columns, measures) in names)
            {
                model.Rename(table, $"The {name}'s");
                foreach (var (column, own) in columns)
                    model.Rename(column, $"{own} [new]");
                foreach (var (measure, own) in measures)
                    model.Rename(measure, $"Sum] {own}");
            }
            Hold("under other names");
            foreach (var (table, name, columns, measures) in names)
            {
                model.Rename(table, name);
                foreach (var (column, own) in columns)
                    model.Rename(column, own);
                foreach (var (measure, own) in measures)
                    model.Rename(measure, own);
            }
            Hold("under the old names");
            asked += made.Count;
            restored += made.Count(m => m.Formula() == m.Text);

            void Hold(string what)
            {
                foreach (var (where, text, formula, isTable, before) in made)
                {
                    if (Ask(model, formula(), isTable) is var after && after == before)
                        continue;
                    apart++;
                    Console.WriteLine($"{where} {what}: {text}\n    {formula()}\n    was {Shortened(before)}\n    is  {Shortened(after)}");
                }
            }
        }
        Console.WriteLine($"{asked} formulas under other names, {apart} otherwise; {restored} have their text again");
        return apart == 0 ? 0 : 2;
    }

    static readonly string[] Names = ["TOCSV(", "TOJSON(", "COLUMNSTATISTICS(", "INFO.", "NAMEOF("];

    static string Shortened(string text) => text.Length > 200 ? text[..200] + "…" : text;

    /// <summary>The values a formula gives, without the names of columns, which are others then.</summary>
    static string Ask(DataModel model, string formula, bool isTable)
    {
        try
        {
            var made = model.Evaluate("EVALUATE " + (isTable ? formula : $"ROW(\"v\", {formula}\n)"), null, new DaxOptions { Now = new DateTime(2024, 5, 6, 7, 8, 9), Seed = 1 });
            return string.Join(" ", Enumerable.Range(0, made.Rows).Select(r => string.Join("|", made.Columns.Select((_, c) => made.Error(r, c)?.Error.ToString() ?? made[r, c].ToString()))));
        }
        catch (DaxException e)
        {
            return $"error {e.Error}: {e.Message}";
        }
    }
}
