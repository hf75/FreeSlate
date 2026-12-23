using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using XlsxCheck.Edits;
using XlsxCheck.Make;

namespace XlsxCheck.Checks;

/// <summary>
/// Undoes and does again: the edits Excel was asked about, the scripts that make workbooks and those that make pivot
/// tables are played step by step, each a step of the workbook's history. Undone one by one, the workbook has to say in
/// every part what it said before the step, and done again what it said after it; a step that was refused must have
/// changed nothing. Formats and shared texts may stay behind. After each step only what changed is calculated, which
/// has to give what calculating everything gives.
/// </summary>
public static class UndoCheck
{
    sealed class Tally
    {
        public int Books, Steps, Refused, Undone, Redone, Failed, Calculated;
        public readonly List<string> Lines = [];

        public void Fail(string line)
        {
            Failed++;
            Lines.Add(line);
        }
    }

    public static int Run(List<string> filters, bool verbose)
    {
        var tally = new Tally();
        foreach (var edit in EditCases.All(filters.Count == 0 ? ["own/"] : filters))
        {
            var bytes = edit.Bytes();
            // All edits of a workbook one after the other, as far as they still can be made.
            var steps = edit.Ops.Where(o => o.Kind != "sheet").Select(o => (o.ToString().Replace('\t', ' '), (Action<Workbook>)(book => EditedCheck.Apply(book, o)), false)).ToList();
            foreach (var touched in (bool[])[false, true])
                Play(edit.Name + (touched ? " (all sheets read)" : ""), () => Workbook.Open(bytes), steps, touched, tally);
        }
        foreach (var script in MakeCheck.Scripts(filters))
        {
            foreach (var block in MakeBlock.Read(script))
            {
                var steps = new List<(string, Action<Workbook>, bool)>();
                var name = block.Sheets[0];
                foreach (var line in block.Lines)
                {
                    if (line.Op == "sheet")
                        name = line[0];
                    else
                    {
                        var on = name;
                        steps.Add((line.Source, book => MakeEngine.Apply(book, book.Sheet(on) ?? throw new InvalidOperationException("no sheet " + on), line), Extensions.WordsOf(line).Any(w => w.Several(line))));
                    }
                }
                Play($"{Path.GetFileNameWithoutExtension(script)}/{block.Name}", block.Book, steps, false, tally);
            }
        }
        foreach (var script in PivotScript.All(filters))
        {
            PivotCheck.ApiPlayer? player = null;
            // Where the values stand is two calls, the first of which was taken.
            var steps = script.Steps.Select(s => ($"{s.Verb} {string.Join(' ', s.Args)}", (Action<Workbook>)(book => (player ??= new PivotCheck.ApiPlayer(book)).Do(s)), s.Verb == "datapos")).ToList();
            Play(script.Name, () =>
            {
                player = null;
                return PivotData.All[script.Data]();
            }, steps, false, tally);
        }
        foreach (var line in verbose ? tally.Lines : tally.Lines.Take(60))
            Console.WriteLine("  " + line);
        Console.WriteLine($"undo: {tally.Books} workbooks, {tally.Steps} steps, {tally.Refused} refused; {tally.Undone} undone, {tally.Redone} done again, {tally.Calculated} calculations held against whole ones; {tally.Failed} otherwise");
        return tally.Failed == 0 ? 0 : 1;
    }

    /// <param name="steps">The steps, and whether one is several calls: refused, it may have changed something nevertheless.</param>
    static void Play(string name, Func<Workbook> open, List<(string Name, Action<Workbook> Do, bool Several)> steps, bool touched, Tally tally)
    {
        tally.Books++;
        try
        {
            using var book = open();
            book.Culture = Culture.DeDE;
            var asked = new DateTime(2026, 12, 1, 10, 30, 0);
            book.Clock = () => asked;
            book.Calculator.Pinned = true;
            book.History.Limit = Math.Max(book.History.Limit, steps.Count);
            if (touched)
                book.TouchAll();
            book.Recalculate();
            var states = new List<Dictionary<string, string>> { State(book) };
            for (var i = 0; i < steps.Count; i++)
            {
                book.History.Begin(i.ToString(System.Globalization.CultureInfo.InvariantCulture));
                tally.Steps++;
                var refused = false;
                try
                {
                    steps[i].Do(book);
                }
                catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException or InvalidDataException or NotSupportedException or FreeSlate.Opc.PasswordException)
                {
                    refused = true;
                    tally.Refused++;
                }
                // What the arrays fill follows the calculation.
                book.Recalculate();
                states.Add(State(book));
                if (refused && !steps[i].Several && Difference(states[^2], states[^1], false) is { } changed)
                    tally.Fail($"{name}: {steps[i].Name}: refused, and yet changed: {changed}");
                Calculate(book, $"{name}: {steps[i].Name}", tally);
            }
            // Back to the beginning, forward to the end, and back again.
            foreach (var back in (bool[])[true, false, true])
            {
                while (back ? book.History.CanUndo : book.History.CanRedo)
                {
                    var step = int.Parse((back ? book.History.Steps : book.History.UndoneSteps)[0] ?? "-1", System.Globalization.CultureInfo.InvariantCulture);
                    if (!(back ? book.History.Undo() : book.History.Redo()))
                    {
                        tally.Fail($"{name}: {steps[step].Name}: not {(back ? "undone" : "done again")}");
                        return;
                    }
                    _ = back ? tally.Undone++ : tally.Redone++;
                    book.Recalculate();
                    if (Difference(states[back ? step : step + 1], State(book), !back) is { } difference)
                        tally.Fail($"{name}: {steps[step].Name}: {(back ? "undone" : "done again")}: {difference}");
                    Calculate(book, $"{name}: {steps[step].Name} {(back ? "undone" : "done again")}", tally);
                }
            }
            // All undone, the sheets hold what they held when they were read.
            using var fresh = open();
            fresh.Culture = Culture.DeDE;
            fresh.Clock = book.Clock;
            fresh.Calculator.Pinned = true;
            fresh.Calculate();
            fresh.TouchAll();
            book.TouchAll();
            if (Difference(State(fresh), State(book), false) is { } rest)
                tally.Fail($"{name}: all undone: {rest}");
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            tally.Fail($"{name}: {e.GetType().Name}: {e.Message.Split('\n')[0]} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FreeSlate", StringComparison.Ordinal))?.Trim()}");
        }
    }

    /// <summary>What the parts of the workbook say: without the results of formulas and what the window shows.</summary>
    static Dictionary<string, string> State(Workbook book)
    {
        var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["links"] = string.Join("; ", book.LinkSources.Select(l => $"{l.Path} {l.State} ({string.Join(", ", l.Sheets)})")),
        };
        using var zip = new ZipArchive(new MemoryStream(book.ToArray()));
        List<string> texts = [];
        if (zip.Entries.FirstOrDefault(e => e.FullName.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase)) is { } shared)
        {
            using var stream = shared.Open();
            texts = XDocument.Load(stream).Root!.Elements().Select(e => string.Concat(e.Nodes().Select(n => n.ToString(SaveOptions.DisableFormatting)))).ToList();
        }
        foreach (var entry in zip.Entries)
        {
            if (entry.FullName.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                continue;
            using var stream = entry.Open();
            // A data model is written with the time, and new tables in it with numbers of their own: what counts is what it says.
            if (entry.FullName.EndsWith("model/item.data", StringComparison.OrdinalIgnoreCase))
            {
                using var model = new MemoryStream();
                stream.CopyTo(model);
                parts[entry.FullName] = string.Join('\n', XlsxCheck.Model.ModelFacts.Of(FreeSlate.Xlsx.Model.ModelFile.Read(model.ToArray())));
                continue;
            }
            if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && !entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                parts[entry.FullName] = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream));
                continue;
            }
            var root = XDocument.Load(stream).Root!;
            foreach (var view in root.Elements().Where(e => e.Name.LocalName is "sheetViews" or "bookViews" or "calcPr").ToList())
                view.Remove();
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName == "f" && e.Parent!.Name.LocalName == "c").ToList())
            {
                formula.Parent!.Elements().Where(e => e.Name.LocalName is "v" or "is").Remove();
                formula.Parent!.SetAttributeValue("t", null);
            }
            foreach (var cell in root.Descendants().Where(e => e.Name.LocalName == "c" && (string?)e.Attribute("t") == "s"))
                cell.Elements().First(e => e.Name.LocalName == "v").Value = texts[int.Parse(cell.Value, System.Globalization.CultureInfo.InvariantCulture)];
            // The cells an array formula or a data table fills come with the calculation.
            var filled = root.Descendants().Where(e => e.Name.LocalName == "f" && (string?)e.Attribute("t") is "array" or "dataTable").Select(e => (string?)e.Attribute("ref"))
                .Where(r => r != null && RangeRef.TryParse(r, out _)).Select(r => RangeRef.Parse(r!)).ToList();
            foreach (var cell in filled.Count == 0 ? [] : root.Descendants().Where(e => e.Name.LocalName == "c").ToList())
            {
                var at = CellRef.Parse((string)cell.Attribute("r")!);
                if (!filled.Exists(f => f.Contains(at.Row, at.Column) && f.First != at))
                    continue;
                cell.Elements().Remove();
                cell.SetAttributeValue("t", null);
                if (cell.Attribute("s") == null)
                    cell.Remove();
            }
            foreach (var array in root.Descendants().Where(e => e.Name.LocalName == "f" && (string?)e.Attribute("t") == "array"))
                array.SetAttributeValue("ref", ((string?)array.Attribute("ref"))?.Split(':')[0]);
            foreach (var row in root.Descendants().Where(e => e.Name.LocalName == "row" && !e.HasElements && e.Attributes().All(a => a.Name.LocalName is "r" or "spans")).ToList())
                row.Remove();
            root.Elements().Where(e => e.Name.LocalName == "dimension").Remove();
            root.Descendants().Attributes("spans").Remove();
            root.Descendants().Attributes().Where(a => a.IsNamespaceDeclaration).Remove();
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName == "f" && e.HasAttributes).ToList())
                formula.ReplaceAttributes(formula.Attributes().Where(a => a.Value != "0" || a.Name.LocalName == "si").OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).ToArray());
            foreach (var empty in root.Descendants().Where(e => !e.HasElements && e.Value.Length == 0))
                empty.RemoveNodes();
            parts[entry.FullName] = root.ToString(SaveOptions.DisableFormatting);
        }
        return parts;
    }

    /// <summary>The first difference between what the parts said and what they say; null where there is none.</summary>
    static string? Difference(Dictionary<string, string> wanted, Dictionary<string, string> given, bool forward)
    {
        foreach (var name in wanted.Keys.Union(given.Keys, StringComparer.OrdinalIgnoreCase).Order(StringComparer.Ordinal))
        {
            var (a, b) = (wanted.GetValueOrDefault(name), given.GetValueOrDefault(name));
            // What the errors of arrays without room need in the file stays when they are gone, and what the formats of check boxes name, as these do.
            if (a == b || a == null && (name.Contains("richData", StringComparison.OrdinalIgnoreCase) || name.Contains("featurePropertyBag", StringComparison.OrdinalIgnoreCase)))
                continue;
            if (a == null || b == null)
                return $"{name} is {(a == null ? "there" : "gone")}";
            if (name.EndsWith("styles.xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith("metadata.xml", StringComparison.OrdinalIgnoreCase))
            {
                if (Grown(XElement.Parse(a), XElement.Parse(b), forward) is not { } lost)
                    continue;
                return $"{name}: {lost}";
            }
            if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || name.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase))
            {
                // In any order; the shared texts may have come since, and the parts that stay.
                var (x, y) = (Lines(a), Lines(b));
                if (x.SetEquals(y) || y.IsProperSupersetOf(x) && y.Except(x).All(Since))
                    continue;
                return $"{name}: {string.Join(" ", x.Except(y).Take(2).Select(l => "-" + l).Concat(y.Except(x).Take(2).Select(l => "+" + l)))}";
            }
            var at = 0;
            while (at < a.Length && at < b.Length && a[at] == b[at])
                at++;
            var from = Math.Max(0, at - 60);
            return $"{name}: '{a[from..Math.Min(a.Length, at + 100)]}' is now '{b[from..Math.Min(b.Length, at + 100)]}'";
        }
        return null;

        static bool Since(string line) => line.Contains("sharedStrings", StringComparison.Ordinal) || line.Contains("ichValue", StringComparison.OrdinalIgnoreCase)
            || line.Contains("featurePropertyBag", StringComparison.OrdinalIgnoreCase);

        // The relationships of parts that came since are numbered in the order these came.
        static HashSet<string> Lines(string text) => XElement.Parse(text).Elements().Select(e =>
        {
            if (Since(e.ToString(SaveOptions.DisableFormatting)))
                e.Attribute("Id")?.Remove();
            return e.ToString(SaveOptions.DisableFormatting);
        }).ToHashSet(StringComparer.Ordinal);
    }

    /// <summary>Whether a part of numbered entries still has the entries it had, with others behind them.</summary>
    static string? Grown(XElement had, XElement has, bool forward)
    {
        foreach (var list in had.Elements())
        {
            var now = has.Element(list.Name);
            if (now == null)
                return $"<{list.Name.LocalName}> is gone";
            if (list.Name.LocalName is "cellStyles" or "cellStyleXfs")
            {
                if (!XNode.DeepEquals(list, now))
                    return $"<{list.Name.LocalName}> is another: {First(list, now) ?? "with more"}";
            }
            else if (list.Name.LocalName is "fonts" or "fills" or "borders" or "cellXfs" or "dxfs" or "numFmts")
            {
                if (First(list, now) is { } other)
                    return $"<{list.Name.LocalName}>: {other}";
            }
        }
        return null;

        static string? First(XElement had, XElement has)
        {
            var (a, b) = (had.Elements().ToList(), has.Elements().ToList());
            for (var i = 0; i < a.Count; i++)
            {
                if (i >= b.Count || !XNode.DeepEquals(a[i], b[i]))
                    return $"entry {i} was {Cut(a[i])} and is {(i < b.Count ? Cut(b[i]) : "gone")}";
            }
            return null;
        }

        static string Cut(XElement element) => element.ToString(SaveOptions.DisableFormatting) is var text && text.Length > 160 ? text[..160] : text;
    }

    /// <summary>Calculates what the step reaches and holds the results against those of a whole calculation.</summary>
    static void Calculate(Workbook book, string step, Tally tally)
    {
        book.Recalculate();
        if (book.NeedsCalculation)
        {
            // Data tables that are calculated only when asked for wait after every change.
            if (book.CalculationMode != CalculationMode.AutomaticExceptTables)
                tally.Fail($"{step}: calculated, and yet something waits");
            return;
        }
        if (RecalcCheck.Differs(book) is { } difference)
            tally.Fail($"{step}: calculated: {difference}");
        tally.Calculated++;
    }
}
