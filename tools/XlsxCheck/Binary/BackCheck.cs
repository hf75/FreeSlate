using System.Diagnostics;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Checks;

namespace XlsxCheck.Binary;

/// <summary>
/// The check that a workbook survives the way into .xlsb and back, without Excel: every workbook the engine opens is
/// written as a binary one and read again, and has to be the same: its cells with values, formulas and formats, and all
/// its parts element by element, but for what the markup says only to say what goes without saying.
/// </summary>
static class BackCheck
{
    /// <summary>What a binary file says otherwise than the workbook it was written from, a line for each kind of difference; the workbook has every sheet written anew.</summary>
    public static List<string> Differences(Workbook book, byte[] written)
    {
        var lines = new List<string>();
        using var again = Workbook.Open(written);
        for (var i = 0; i < Math.Max(book.Sheets.Count, again.Sheets.Count); i++)
        {
            if (i < Math.Min(book.Sheets.Count, again.Sheets.Count) && again.Sheets[i] is { } sheet)
            {
                sheet.Load();
                RoundtripCheck.SameSheet(book.Sheets[i], sheet, lines, markup: false, records: true);
            }
            else
                lines.Add($"{book.Sheets.Count} sheets -> {again.Sheets.Count}");
        }
        book.TouchAll();
        using var before = OpcPackage.Open(book.ToArray());
        using var after = XlsbPackage.Open(written, new Diagnostics());
        var compare = new MarkupCompare(1) { Silent = true, Leave = ["sharedStrings"] };
        compare.Packages("it", before, after, []);
        // The fonts of runs of text stand among those of the cells in a binary workbook.
        lines.AddRange(compare.Differences.Where(d => d.Key != "styles styleSheet fonts font: more").Select(d => d.Key + " " + string.Join(" ", d.Value.Examples)));
        return lines;
    }

    /// <param name="from">A folder whose workbooks are taken instead of those of the projects (those "XlsxCheck made --keep" makes, say).</param>
    public static int Run(List<string> filters, int show, List<string> parts, string? keep, string? from = null)
    {
        // The texts are compared where the cells are: a workbook written anew has each of them once, in the order of the cells.
        var compare = new MarkupCompare(show) { Silent = true, Leave = ["sharedStrings"] };
        var names = from == null ? Repo.Selected(filters)
            : Directory.EnumerateFiles(from, "*.xls?").Select(f => Path.GetFileName(f)).Where(n => filters.Count == 0 || filters.Exists(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).ToList();
        var (books, closed, failed, sheets, others, cells, alike) = (0, 0, 0, 0, 0, 0L, 0);
        var notes = new Dictionary<string, (int Count, string First)>(StringComparer.Ordinal);
        var lines = new List<string>();
        var time = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 4) }, name =>
        {
            Workbook book;
            byte[] original;
            using (var file = new FileStream(from == null ? Repo.File(name) : Path.Combine(from, name), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                original = new byte[file.Length];
                file.ReadExactly(original);
            }
            try
            {
                book = Workbook.Open(original, Repo.Password(name));
                foreach (var sheet in book.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                lock (compare)
                    closed++;
                return;
            }
            var found = new List<string>();
            var diagnostics = new Diagnostics();
            var (count, same, other) = (0L, 0, 0);
            using (book)
            {
                byte[] written;
                OpcPackage engine;
                Workbook again;
                try
                {
                    // Every sheet counts as changed, so that what follows its cells (the values charts keep) is as in the .xlsx it is held against.
                    book.TouchAll();
                    written = book.ToArray(WorkbookFormat.Binary);
                    engine = XlsbPackage.Open(written, diagnostics);
                    again = Repo.Opened(written, WorkbookFormat.Binary);
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    lock (compare)
                    {
                        books++;
                        failed++;
                        Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}\n{(show > 2 ? e.StackTrace : e.StackTrace?.Split('\n').FirstOrDefault())}");
                    }
                    return;
                }
                if (keep != null)
                {
                    lock (compare)
                    {
                        Directory.CreateDirectory(keep);
                        File.WriteAllBytes(Path.Combine(keep, name.Replace('/', '_') + ".xlsb"), written);
                    }
                }
                using (engine)
                using (again)
                {
                    if (parts.Count == 0 || parts.Contains("cells"))
                    {
                        if (again.Sheets.Count != book.Sheets.Count)
                            found.Add($"{book.Sheets.Count} sheets -> {again.Sheets.Count}");
                        for (var i = 0; i < Math.Min(again.Sheets.Count, book.Sheets.Count); i++)
                        {
                            var (x, y) = (book.Sheets[i], again.Sheets[i]);
                            if (x.Name != y.Name || x.Kind != y.Kind || x.Visibility != y.Visibility)
                                found.Add($"sheet {i}: {x.Name}/{x.Kind}/{x.Visibility} -> {y.Name}/{y.Kind}/{y.Visibility}");
                            if (!x.HasCells || !y.HasCells)
                                continue;
                            var here = new List<string>();
                            try
                            {
                                y.Load();
                                count += RoundtripCheck.SameSheet(x, y, here, markup: false, records: true);
                            }
                            catch (Exception e) when (e is InvalidDataException or FormatException or System.Xml.XmlException)
                            {
                                here.Add($"{x.Name}: does not read: {e.Message}");
                            }
                            if (here.Count == 0)
                                same++;
                            else
                                other++;
                            found.AddRange(here.Take(show));
                        }
                    }
                    // What saving it as .xlsx gives, every sheet written from what it is: the state both files stand for.
                    using var before = OpcPackage.Open(book.ToArray());
                    lock (compare)
                    {
                        books++;
                        cells += count;
                        sheets += same;
                        others += other;
                        lines.AddRange(found.Select(n => name + " " + n));
                        if (parts.Count == 0 || parts.Exists(p => p != "cells"))
                            alike += compare.Packages(name, before, engine, parts) && other == 0 ? 1 : 0;
                        foreach (var note in diagnostics.Notes.Distinct())
                        {
                            var (c, first) = notes.GetValueOrDefault(note, (0, name));
                            notes[note] = (c + 1, first);
                        }
                    }
                }
            }
        });
        foreach (var line in lines.Order(StringComparer.Ordinal))
            Console.WriteLine("  " + line);
        Console.WriteLine("differences (how often, in how many workbooks):");
        compare.Print(600);
        foreach (var (note, (count, first)) in notes.OrderByDescending(n => n.Value.Count).Take(show * 20))
            Console.WriteLine($"  note {count,4} {ReadCheck.Short(note)} ({first})");
        Console.WriteLine($"xlsbwrite back: {books} workbooks, {failed} not written or read again, {closed} not opened at all; {alike} the same in everything; "
            + $"parts {compare.Parts.Sum(p => p.Value.Same)} the same, {compare.Parts.Sum(p => p.Value.Other)} otherwise; "
            + $"sheets' cells {sheets} the same, {others} otherwise ({cells} cells); {time.Elapsed.TotalSeconds:0} s");
        return failed == 0 ? 0 : 1;
    }
}
