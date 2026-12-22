using System.Collections.Concurrent;
using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the heights and widths the engine fits rows and columns to against those Excel wrote into the workbooks: a row
/// that is not marked as set by hand has the height Excel fitted it to, and a row the file gives no height the default
/// one. Only workbooks count that Excel wrote on a screen of 96 dots per inch with the workbook's default font there: their default
/// row is as high as the engine's. A column marked as fitted (bestFit) had its width when it was fitted, which may be
/// long ago: how many of them are as the engine fits them now is told, but not held against anything.
/// </summary>
public static class FittedCheck
{
    public static int Run(List<string> names, bool verbose)
    {
        var results = new ConcurrentDictionary<string, string>(StringComparer.Ordinal);
        var details = new ConcurrentBag<string>();
        long rows = 0, same = 0, near = 0, tall = 0, tallSame = 0, columns = 0, columnsSame = 0, columnsNear = 0;
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            try
            {
                using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
                if (!book.Package.Exists("/docProps/app.xml") || book.Package.ReadXml("/docProps/app.xml").Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "Application")?.Value != "Microsoft Excel")
                    return;
                long all = 0, equal = 0;
                foreach (var sheet in book.Sheets.Where(s => s.HasCells))
                {
                    sheet.Load();
                    var fitting = new Fitting(sheet);
                    var defaults = FreeSlate.Xlsx.Editing.SheetSections.Find(sheet, "sheetFormatPr");
                    if (defaults == null || !double.TryParse((string?)defaults.Attribute("defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out var points)
                        || (string?)defaults.Attribute("customHeight") is "1" or "true" || Math.Abs(points * 4 / 3 - fitting.Unlisted) > 0.01)
                        continue;
                    for (var r = 0; r < sheet.Cells.RowCount; r++)
                    {
                        if (sheet.Cells.Row(r) is not { } row || (row.Flags & RowFlags.CustomHeight) != 0)
                            continue;
                        var excel = double.IsNaN(row.Height) ? fitting.Unlisted : (int)Math.Round(row.Height * 4 / 3, MidpointRounding.AwayFromZero);
                        var mine = fitting.Fitted(r);
                        all++;
                        Interlocked.Increment(ref rows);
                        if (excel != fitting.Unlisted)
                            Interlocked.Increment(ref tall);
                        if (excel == mine)
                        {
                            equal++;
                            Interlocked.Increment(ref same);
                            if (excel != fitting.Unlisted)
                                Interlocked.Increment(ref tallSame);
                            continue;
                        }
                        if (Math.Abs(excel - mine) <= 1)
                            Interlocked.Increment(ref near);
                        if (verbose)
                            details.Add($"{name}\t{sheet.Name}\trow {r + 1}\t{excel}\t{mine}\t{Why(book, sheet, row, r)}");
                    }
                    var list = FreeSlate.Xlsx.Editing.ColumnList.Read(sheet);
                    foreach (var (first, last, look) in list.Runs.Where(l => l.Look is { BestFit: true, Hidden: false } && l.Last - l.First < 100))
                    {
                        var needed = fitting.Columns(first, last, 0, Grid.Rows - 1);
                        for (var c = first; c <= last; c++)
                        {
                            if (needed[c - first] == 0)
                                continue;
                            var pixels = sheet.ColumnPixels(c);
                            Interlocked.Increment(ref columns);
                            if (pixels == needed[c - first])
                                Interlocked.Increment(ref columnsSame);
                            else
                            {
                                if (Math.Abs(pixels - needed[c - first]) <= 1)
                                    Interlocked.Increment(ref columnsNear);
                                if (verbose)
                                    details.Add($"{name}\t{sheet.Name}\tcolumn {CellRef.ColumnName(c)}\t{pixels}\t{needed[c - first]}\t");
                            }
                        }
                    }
                }
                if (all > 0)
                    results[name] = equal == all ? $"ok {all}" : $"{all - equal} of {all} rows otherwise";
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                results[name] = "failed: " + e.GetType().Name + " " + e.Message;
            }
        });
        if (verbose)
        {
            Directory.CreateDirectory(Repo.Runs);
            File.WriteAllLines(Path.Combine(Repo.Runs, "fitted-differences.tsv"), details.Order(StringComparer.Ordinal));
        }
        Console.WriteLine($"fitted: {results.Count} workbooks, {results.Values.Count(v => v.StartsWith("ok", StringComparison.Ordinal))} with every row as Excel; "
            + $"rows {same:N0} of {rows:N0} ({near:N0} a pixel off), of the rows higher or lower than the default {tallSame:N0} of {tall:N0}; "
            + $"fitted columns {columnsSame:N0} of {columns:N0} as wide ({columnsNear:N0} a pixel off)");
        if (names.Count == Repo.Workbooks().Count)
            Baseline.Update("fitted", results);
        return 0;
    }

    /// <summary>What the row holds that may be behind its height: the first cell with the highest font, a wrapped or a turned text.</summary>
    static string Why(Workbook book, Worksheet sheet, Row row, int index)
    {
        var told = new List<string>();
        if ((row.Flags & (RowFlags.ThickTop | RowFlags.ThickBottom)) != 0)
            told.Add(((row.Flags & RowFlags.ThickTop) != 0 ? "thickTop " : "") + ((row.Flags & RowFlags.ThickBottom) != 0 ? "thickBottom" : ""));
        for (var k = 0; k < row.Count && told.Count < 4; k++)
        {
            var format = book.Styles.CellFormat(row.Cells[k].Style);
            var alignment = format.Alignment;
            if (format.Font.Size == book.Styles.DefaultFont.Size && format.Font.Name == book.Styles.DefaultFont.Name && !alignment.WrapText && alignment.TextRotation == 0 && sheet.RichText(index, row.Cells[k].Column) == null)
                continue;
            var text = sheet.Text(index, row.Cells[k].Column).ReplaceLineEndings("|");
            told.Add($"{CellRef.ColumnName(row.Cells[k].Column)}:{format.Font.Name} {format.Font.Size}{(format.Font.Bold ? " b" : "")}{(format.Font.Italic ? " i" : "")}{(alignment.WrapText ? " wrap" : "")}{(alignment.TextRotation != 0 ? $" turned {alignment.TextRotation}" : "")}{(sheet.RichText(index, row.Cells[k].Column) != null ? " rich" : "")} {alignment.Vertical} {sheet.OwnPixels(row.Cells[k].Column)}px '{(text.Length > 60 ? text[..60] + "…" : text)}'");
        }
        return string.Join("; ", told);
    }
}
