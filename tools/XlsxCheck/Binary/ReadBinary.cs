using System.Diagnostics;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Checks;

namespace XlsxCheck.Binary;

/// <summary>
/// The check of what the engine reads from .xlsb: the workbooks Excel saved in both formats, those it made for the
/// check of writing and the projects' own, each turned into the parts of an .xlsx file by the engine and held against
/// the parts Excel wrote, element by element, and the cells against the cells.
/// </summary>
static class ReadBinary
{
    public static int Run(List<(string Name, string Binary, string Truth)> chosen, List<string> filters, int show, List<string> parts, string? keep)
    {
        var compare = new MarkupCompare(show);
        var (books, failed, sheets, others, cells) = (0, 0, 0, 0, 0L);
        var skipped = new SortedDictionary<string, (int Count, string First)>(StringComparer.Ordinal);
        var notes = new Dictionary<string, (int Count, string First)>(StringComparer.Ordinal);
        var lines = new List<string>();
        var time = Stopwatch.StartNew();
        foreach (var (name, binary, truth) in chosen.Where(n => filters.Count == 0 || filters.Any(f => n.Name.Contains(f, StringComparison.OrdinalIgnoreCase))))
        {
            if (!File.Exists(binary) || !File.Exists(truth))
                continue;
            books++;
            var diagnostics = new Diagnostics();
            var bytes = File.ReadAllBytes(binary);
            OpcPackage engine;
            Workbook book;
            try
            {
                engine = XlsbPackage.Open(bytes, diagnostics);
                book = Repo.Opened(bytes, WorkbookFormat.Binary);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                failed++;
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}\n{(show > 2 ? e.StackTrace : e.StackTrace?.Split('\n').FirstOrDefault())}");
                continue;
            }
            if (keep != null)
            {
                Directory.CreateDirectory(keep);
                using var file = File.Create(Path.Combine(keep, name.Replace('/', '_') + ".xlsx"));
                engine.Save(file);
            }
            foreach (var (part, types) in diagnostics.Skips)
            {
                foreach (var (type, count) in types)
                {
                    var key = part + " " + XlsbRecordNames.Name(type);
                    var (c, first) = skipped.GetValueOrDefault(key, (0, name));
                    skipped[key] = (c + count, first);
                }
            }
            foreach (var note in diagnostics.Notes.Distinct())
            {
                var (c, first) = notes.GetValueOrDefault(note, (0, name));
                notes[note] = (c + 1, first);
            }
            using (book)
            using (engine)
            using (var excel = OpcPackage.Open(File.ReadAllBytes(truth)))
            {
                Parts(compare, name, excel, engine, parts);
                if (parts.Count > 0 && !parts.Contains("cells"))
                    continue;
                using var theirs = Repo.Opened(File.ReadAllBytes(truth), WorkbookFormat.OpenXml);
                for (var i = 0; i < Math.Min(theirs.Sheets.Count, book.Sheets.Count); i++)
                {
                    var (x, y) = (theirs.Sheets[i], book.Sheets[i]);
                    if (!x.HasCells || !y.HasCells)
                        continue;
                    var found = new List<string>();
                    try
                    {
                        x.Load();
                        y.Load();
                        cells += RoundtripCheck.SameSheet(x, y, found, markup: false);
                    }
                    catch (Exception e) when (e is InvalidDataException or FormatException or System.Xml.XmlException)
                    {
                        found.Add($"{x.Name}: does not read: {e.Message}");
                    }
                    if (found.Count == 0)
                        sheets++;
                    else
                    {
                        others++;
                        lines.AddRange(found.Take(show).Select(n => name + " " + n));
                    }
                }
            }
        }
        foreach (var line in lines)
            Console.WriteLine("  " + line);
        Console.WriteLine("differences (how often, in how many workbooks):");
        compare.Print(400);
        if (skipped.Count > 0)
            Console.WriteLine("records left out: " + string.Join(", ", skipped.Select(s => $"{s.Key} {s.Value.Count} ({s.Value.First})")));
        foreach (var (note, (count, first)) in notes.OrderByDescending(n => n.Value.Count).Take(show * 20))
            Console.WriteLine($"  note {count,4} {ReadCheck.Short(note)} ({first})");
        Console.WriteLine($"xlsbwrite read: {books} workbooks, {failed} not opened; parts {compare.Parts.Sum(p => p.Value.Same)} the same, {compare.Parts.Sum(p => p.Value.Other)} otherwise; "
            + $"sheets' cells {sheets} the same, {others} otherwise ({cells} cells); {time.Elapsed.TotalSeconds:0} s");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>Holds every part of markup against the other package's.</summary>
    static void Parts(MarkupCompare compare, string name, OpcPackage excel, OpcPackage engine, List<string> parts)
    {
        bool Wanted(string part) => part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && part != OpcPackage.ContentTypesPart && (parts.Count == 0 || parts.Contains(MarkupCompare.Kind(part)));
        foreach (var part in excel.PartNames.Where(Wanted).Order(StringComparer.Ordinal))
        {
            if (engine.Exists(part))
                compare.Compare(name, excel, engine, part);
            else
                compare.Alone(name, part, excel: true);
        }
        foreach (var part in engine.PartNames.Where(Wanted).Order(StringComparer.Ordinal))
        {
            if (!excel.Exists(part))
                compare.Alone(name, part, excel: false);
        }
    }
}
