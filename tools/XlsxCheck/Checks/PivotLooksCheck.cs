using System.Globalization;
using System.Text.Json.Nodes;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

// XlsxCheck pivot looks: what the cells of pivot tables look like and how wide their columns are after a refresh: the
// corpus's tables refreshed by the engine, cell by cell held against what Excel's refresh left.
public static partial class PivotCheck
{
    sealed class LookTally
    {
        public int Tables, Same, Cells, OtherCells, Columns, OtherColumns, Formats, OtherFormats;

        public void Print(string what) =>
            Console.WriteLine($"  {what}: {Tables} tables, {Same} look as Excel's; of {Cells} cells {OtherCells} otherwise, of {Columns} columns {OtherColumns} of another width, of {Formats} formats {OtherFormats} kept otherwise");
    }

    static int Looks(List<string> filters, bool verbose)
    {
        Console.WriteLine("pivot looks: the cells' formats and the columns' widths after a refresh, against Excel's");
        var corpus = new LookTally();
        var folder = Path.Combine(Repo.Corpus, "questions", "pivot", "corpus");
        foreach (var answer in Directory.GetFiles(folder, "*.json").Order(StringComparer.Ordinal))
        {
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            var name = (string)node["name"]!;
            var refreshed = Path.Combine(Repo.Artifacts, "pivot", "refreshed", name.Replace('/', Path.DirectorySeparatorChar));
            if (node["facts"] is not null && Chosen(filters, name) && node["errors"] is not JsonArray { Count: > 0 } && File.Exists(refreshed))
                Hold(name, File.ReadAllBytes(Repo.File(name)), File.ReadAllBytes(refreshed), corpus, verbose);
        }
        corpus.Print("corpus");
        // Excel's own tables refreshed once more look as they did.
        var own = new LookTally();
        foreach (var script in PivotScript.All(filters))
        {
            var made = Path.Combine(Repo.Artifacts, "pivot", "own", script.Name + ".xlsx");
            if (File.Exists(made))
                Hold(script.Name, File.ReadAllBytes(made), File.ReadAllBytes(made), own, verbose);
        }
        own.Print("own");
        return 0;
    }

    static void Hold(string name, byte[] before, byte[] after, LookTally tally, bool verbose)
    {
        using var engine = Workbook.Open(before, Repo.Password(name));
        engine.Culture = Culture.DeDE;
        try
        {
            foreach (var cache in engine.PivotCaches)
                cache.Refresh();
        }
        catch (InvalidOperationException)
        {
            return;
        }
        using var excel = Workbook.Open(after);
        foreach (var theirs in excel.PivotTables)
        {
            if (engine.Sheet(theirs.Sheet.Name)?.PivotTable(theirs.Name) is not { } mine || !mine.TableRange.Equals(theirs.TableRange))
                continue;
            tally.Tables++;
            var said = new List<string>();
            var range = theirs.TableRange;
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    tally.Cells++;
                    var (have, want) = (Look(mine.Sheet, r, c), Look(theirs.Sheet, r, c));
                    if (have == want)
                        continue;
                    tally.OtherCells++;
                    said.Add($"{new CellRef(r, c)} ({theirs.Sheet[r, c]}): {Unlike(have, want)}");
                }
            }
            for (var c = range.Column; c <= range.LastColumn && theirs.AutoFit; c++)
            {
                tally.Columns++;
                var (have, want) = (mine.Sheet.ColumnWidth(c), theirs.Sheet.ColumnWidth(c));
                if (Math.Abs(have - want) < 0.08)
                    continue;
                tally.OtherColumns++;
                said.Add($"{CellRef.ColumnName(c)}: {have.ToString("0.##", CultureInfo.InvariantCulture)} wide / {want.ToString("0.##", CultureInfo.InvariantCulture)}");
            }
            static List<string> Areas(PivotTable table) => [.. table.Formats.Select(f => string.Join(" ", f.Area.ToString().Split(' ').Order(StringComparer.Ordinal)))];
            var (kept, left) = (Areas(mine), Areas(theirs));
            tally.Formats += left.Count;
            foreach (var area in left.Except(kept).Concat(kept.Except(left)).ToList())
            {
                tally.OtherFormats++;
                said.Add($"format {area}: {(kept.Contains(area) ? "too many" : "missing")}");
            }
            if (said.Count == 0)
            {
                tally.Same++;
                continue;
            }
            Console.WriteLine($"  {name} {theirs.Sheet.Name}!{range} {theirs.Name}: {said.Count} otherwise");
            foreach (var line in said.Take(verbose ? 500 : 3))
                Console.WriteLine("    " + line);
        }
    }

    /// <summary>What a cell looks like, in words.</summary>
    static string Look(Worksheet sheet, int row, int column)
    {
        var style = sheet.Style(row, column);
        return string.Join("; ", style.Font, style.Fill, style.Border, style.Alignment, style.NumberFormatCode, style.Protection);
    }

    /// <summary>The first piece in which two looks are not alike.</summary>
    static string Unlike(string have, string want)
    {
        var (a, b) = (have.Split([';', ','], StringSplitOptions.TrimEntries), want.Split([';', ','], StringSplitOptions.TrimEntries));
        var other = Enumerable.Range(0, Math.Min(a.Length, b.Length)).Where(i => a[i] != b[i]).Select(i => $"{a[i]} / {b[i]}").Take(4).ToList();
        return other.Count > 0 ? string.Join(", ", other) : $"{have} / {want}";
    }
}
