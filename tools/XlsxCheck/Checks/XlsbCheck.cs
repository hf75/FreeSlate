using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;

namespace XlsxCheck.Checks;

/// <summary>
/// The check of binary workbooks (.xlsb). Reading: each binary workbook Excel made (the corpus's workbooks Excel saved
/// as .xlsb) and each project's binary workbook is opened by the engine and held against the engine's reading of the
/// .xlsx Excel saved from it: the sheets with their names, kinds and states, every cell's value, formula, format and
/// flags, the rows, and what the sheet's markup holds besides (columns, merged cells, rules, validations, links, print
/// settings); and each part the engine made from records against Excel's part, byte for byte. Writing: see Write.
/// </summary>
public static class XlsbCheck
{
    /// <summary>The parts made from records, by kind, as the comparison of parts counts them.</summary>
    static string Kind(string part)
    {
        var name = part.TrimStart('/');
        var slash = name.LastIndexOf('/');
        var file = slash < 0 ? name : name[(slash + 1)..];
        var folder = slash < 0 ? "" : name[..slash];
        var stem = new string(file.TakeWhile(c => !char.IsDigit(c) && c != '.').ToArray());
        return folder.EndsWith("worksheets", StringComparison.Ordinal) ? "worksheet"
            : folder.EndsWith("chartsheets", StringComparison.Ordinal) ? "chartsheet"
            : folder.EndsWith("macrosheets", StringComparison.Ordinal) ? "macrosheet"
            : folder.EndsWith("dialogsheets", StringComparison.Ordinal) ? "dialogsheet"
            : stem;
    }

    static readonly HashSet<string> Converted = new(StringComparer.Ordinal)
    {
        "workbook", "styles", "sharedStrings", "worksheet", "chartsheet", "macrosheet", "dialogsheet", "comments", "table", "calcChain", "externalLink",
    };

    public static int Read(List<string> filters, bool verbose)
    {
        var keys = XlsbBooks.Chosen().Select(n => "corpus/" + n).Concat(XlsbBooks.Projects().Select(n => "projects/" + n))
            .Where(k => filters.Count == 0 || filters.Any(f => k.Contains(f, StringComparison.OrdinalIgnoreCase))).ToList();
        int books = 0, opened = 0, failed = 0, sameBooks = 0;
        long cells = 0;
        int sheetsSame = 0, sheetsOther = 0;
        var partsSame = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var partsOther = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var skipped = new SortedDictionary<string, SortedDictionary<int, (int Count, int Books)>>(StringComparer.Ordinal);
        var notes = new Dictionary<string, int>(StringComparer.Ordinal);
        var report = new List<string>();
        foreach (var key in keys)
        {
            var folder = XlsbBooks.Folder(key);
            var source = key.StartsWith("corpus/", StringComparison.Ordinal) ? Path.Combine(folder, "excel.xlsb") : XlsbBooks.ProjectFile(key["projects/".Length..]);
            var truth = Path.Combine(folder, "excel.xlsx");
            if (!File.Exists(source) || !File.Exists(truth) || Locked(truth))
                continue;
            books++;
            var lines = new List<string>();
            var diagnostics = new Diagnostics();
            OpcPackage? mine = null;
            Workbook? book;
            try
            {
                var bytes = File.ReadAllBytes(source);
                mine = XlsbPackage.Open(bytes, diagnostics);
                book = Repo.Opened(bytes, FreeSlate.Xlsx.WorkbookFormat.Binary);
                opened++;
            }
            catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException)
            {
                failed++;
                report.Add($"{key}: does not open: {e.Message}");
                mine?.Dispose();
                continue;
            }
            foreach (var (part, types) in diagnostics.Skips)
            {
                if (!skipped.TryGetValue(part, out var counts))
                    skipped[part] = counts = [];
                foreach (var (type, count) in types)
                {
                    var (c, b) = counts.GetValueOrDefault(type);
                    counts[type] = (c + count, b + 1);
                }
            }
            foreach (var note in diagnostics.Notes.Distinct())
                notes[note] = notes.GetValueOrDefault(note) + 1;

            // The engine's package kept beside Excel's, to look into.
            using (var file = File.Create(Path.Combine(folder, "engine.xlsx")))
                mine.Save(file);
            using var theirsPackage = OpcPackage.Open(File.ReadAllBytes(truth));
            using var theirs = Workbook.Open(File.ReadAllBytes(truth));
            using (book)
            using (mine)
            {
                // The sheets: names, kinds, states.
                var a = theirs.Sheets.Select(s => $"{s.Name}|{s.Kind}|{s.Visibility}").ToList();
                var b = book.Sheets.Select(s => $"{s.Name}|{s.Kind}|{s.Visibility}").ToList();
                if (!a.SequenceEqual(b))
                    lines.Add($"sheets: Excel {string.Join(", ", a)}; engine {string.Join(", ", b)}");
                for (var i = 0; i < Math.Min(theirs.Sheets.Count, book.Sheets.Count); i++)
                {
                    var (x, y) = (theirs.Sheets[i], book.Sheets[i]);
                    if (x.Kind != SheetKind.Worksheet || y.Kind != SheetKind.Worksheet)
                        continue;
                    var sheetNotes = new List<string>();
                    try
                    {
                        x.Load();
                        y.Load();
                        cells += RoundtripCheck.SameSheet(x, y, sheetNotes);
                    }
                    catch (Exception e) when (e is InvalidDataException or FormatException or System.Xml.XmlException)
                    {
                        sheetNotes.Add($"{x.Name}: does not read: {e.Message}");
                    }
                    if (sheetNotes.Count == 0)
                        sheetsSame++;
                    else
                    {
                        sheetsOther++;
                        lines.AddRange(sheetNotes.Take(verbose ? int.MaxValue : 6));
                    }
                }

                // The parts made from records, byte for byte.
                foreach (var part in theirsPackage.PartNames.Where(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).Order(StringComparer.Ordinal))
                {
                    var kind = Kind(part);
                    if (!Converted.Contains(kind))
                        continue;
                    if (!mine.Exists(part))
                    {
                        partsOther[kind] = partsOther.GetValueOrDefault(kind) + 1;
                        lines.Add($"{part}: the engine has none");
                        continue;
                    }
                    var (p, q) = (theirsPackage.ReadBytes(part), mine.ReadBytes(part));
                    if (p.AsSpan().SequenceEqual(q))
                        partsSame[kind] = partsSame.GetValueOrDefault(kind) + 1;
                    else
                    {
                        partsOther[kind] = partsOther.GetValueOrDefault(kind) + 1;
                        lines.Add($"{part}: {Differ(p, q)}");
                    }
                }
            }
            if (lines.Count == 0)
                sameBooks++;
            else
                report.Add($"{key}:\n      " + string.Join("\n      ", lines.Take(verbose ? int.MaxValue : 8)));
        }

        foreach (var line in report)
            Console.WriteLine("  " + line);
        Console.WriteLine();
        if (skipped.Count > 0)
        {
            Console.WriteLine("Records left out (records, workbooks):");
            foreach (var (part, counts) in skipped)
                Console.WriteLine($"  {part}: " + string.Join(", ", counts.OrderByDescending(c => c.Value.Books).Select(c => $"{XlsbRecordNames.Name(c.Key)} {c.Value.Count}/{c.Value.Books}")));
        }
        if (notes.Count > 0)
        {
            Console.WriteLine("Notes (workbooks):");
            foreach (var (note, count) in notes.OrderByDescending(n => n.Value).Take(verbose ? int.MaxValue : 25))
                Console.WriteLine($"  {count,4} {ReadCheck.Short(note)}");
        }
        Console.WriteLine($"xlsb read: {books} workbooks, {opened} opened, {failed} not; {sameBooks} read as Excel's .xlsx in every respect checked");
        Console.WriteLine($"  sheets: {sheetsSame} the same, {sheetsOther} otherwise; {cells} cells compared");
        Console.WriteLine("  parts the same / otherwise: " + string.Join(", ", partsSame.Keys.Union(partsOther.Keys).Order(StringComparer.Ordinal)
            .Select(k => $"{k} {partsSame.GetValueOrDefault(k)}/{partsOther.GetValueOrDefault(k)}")));
        return failed == 0 ? 0 : 1;
    }

    /// <summary>Where two parts first differ, with a little of each around it.</summary>
    static string Differ(byte[] a, byte[] b)
    {
        var length = Math.Min(a.Length, b.Length);
        var at = 0;
        while (at < length && a[at] == b[at])
            at++;
        return $"differs at {at} of {a.Length}/{b.Length}: Excel '{Around(a, at)}' engine '{Around(b, at)}'";

        static string Around(byte[] bytes, int at)
        {
            var start = Math.Max(0, at - 40);
            var end = Math.Min(bytes.Length, at + 80);
            return Encoding.UTF8.GetString(bytes, start, end - start).Replace("\r", "\\r").Replace("\n", "\\n");
        }
    }

    /// <summary>Whether another program holds the file open (an Excel of another check still at work on it).</summary>
    static bool Locked(string path)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return false;
        }
        catch (IOException)
        {
            return true;
        }
    }

    public static int Write(List<string> filters, bool verbose, bool excel) => 0;
}
