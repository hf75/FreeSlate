using System.Runtime.Versioning;
using FreeSlate;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>
/// The engine's writing held against Excel: each workbook is saved with every sheet written anew from its cells, and
/// Excel is asked about the result as it was asked about the original. It has to say the same: the same sheets, in
/// each cell the same value, formula and shown text, the same names, and the same values after calculating.
/// </summary>
[SupportedOSPlatform("windows")]
public static partial class Truth
{
    [System.Text.RegularExpressions.GeneratedRegex(@"\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY)\(", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex Volatile();

    public static int Rewritten(List<string> names, bool redo, bool verbose)
    {
        var lines = redo ? [] : Baseline.Load("rewritten");
        var results = new Dictionary<string, string>();
        var work = Path.Combine(Repo.Artifacts, "rewritten-work");
        Directory.CreateDirectory(work);
        var (asked, alike, different, failed, skipped) = (0, 0, 0, 0, 0);
        ExcelSession? excel = null;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        try
        {
            foreach (var name in names)
            {
                if (lines.ContainsKey(name))
                {
                    skipped++;
                    continue;
                }
                var original = TruthFile.Load(name);
                if (original == null || original.Skipped != null || original.Failure != null)
                    continue;
                byte[] bytes;
                try
                {
                    using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
                    book.TouchAll();
                    bytes = book.ToArray();
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    results[name] = $"fail engine: {e.GetType().Name}: {ReadCheck.Short(e.Message)}";
                    failed++;
                    continue;
                }
                // Under the name the workbook has (formulas that name their own file show it), in a folder of its own.
                var folder = Path.Combine(work, $"w{asked}");
                Directory.CreateDirectory(folder);
                var path = Path.Combine(folder, Path.GetFileName(name));
                File.WriteAllBytes(path, bytes);
                asked++;
                excel ??= new ExcelSession();
                var session = excel;
                try
                {
                    var json = session.Step(() => Patient(session, () => Dump(session, path)));
                    // A link to another workbook is shown with the folder it is looked for in: that of the workbook asked about.
                    var folders = new[] { Path.GetDirectoryName(Repo.File(name))! + Path.DirectorySeparatorChar, folder + Path.DirectorySeparatorChar };
                    var notes = Compare(original, TruthFile.Parse(new MemoryStream(json)), folders);
                    if (notes.Count == 0)
                    {
                        alike++;
                        results[name] = $"ok {original.Sheets.Sum(s => s.Cells.Count)} cells";
                    }
                    else
                    {
                        different++;
                        results[name] = $"diff {notes.Count} notes: {ReadCheck.Short(notes[0])}";
                        if (verbose)
                        {
                            Console.WriteLine($"{name}:");
                            foreach (var note in notes.Take(12))
                                Console.WriteLine($"    {note}");
                        }
                    }
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    results[name] = $"fail Excel: {ReadCheck.Short(e.Message)}";
                    failed++;
                    if (verbose)
                        Console.WriteLine($"{name}: {results[name]}");
                    if (session.Broken)
                    {
                        excel = null;
                        Console.WriteLine($"  over the limit, Excel ended: {name}");
                    }
                    else
                    {
                        try { session.CloseAll(); }
                        catch (Exception) { session.Dispose(); excel = null; }
                    }
                }
                try { Directory.Delete(folder, recursive: true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                if (asked % 100 == 0)
                {
                    Console.WriteLine($"  {asked} workbooks, {alike} alike, {different} different, {failed} failed, {clock.Elapsed.TotalSeconds:F0} s");
                    Baseline.Update("rewritten", results, quiet: true);
                }
            }
        }
        finally
        {
            excel?.Dispose();
        }
        Console.WriteLine($"rewritten: {asked} workbooks written anew and shown to Excel: {alike} alike, {different} different, {failed} failed; {skipped} asked before; {clock.Elapsed.TotalSeconds:F0} s");
        Baseline.Update("rewritten", results);
        return 0;
    }

    /// <summary>What Excel says otherwise about the workbook written anew.</summary>
    static List<string> Compare(TruthFile before, TruthFile after, string[] folders)
    {
        var notes = new List<string>();
        string? Plain(string? text)
        {
            if (text == null || !text.Contains(":\\", StringComparison.Ordinal))
                return text;
            foreach (var folder in folders)
                text = text.Replace(folder, "", StringComparison.OrdinalIgnoreCase);
            return text;
        }

        void Note(string text)
        {
            if (notes.Count < 40)
                notes.Add(text);
        }

        if (after.Failure != null)
        {
            Note($"Excel: {after.Failure}");
            return notes;
        }
        if (before.Date1904 != after.Date1904)
            Note("date system");
        if (before.Sheets.Count != after.Sheets.Count)
            Note($"sheets {before.Sheets.Count} -> {after.Sheets.Count}");
        var uncertain = false;
        for (var i = 0; i < Math.Min(before.Sheets.Count, after.Sheets.Count); i++)
        {
            var (a, b) = (before.Sheets[i], after.Sheets[i]);
            if (a.Name != b.Name || a.Kind != b.Kind || a.Visible != b.Visible || a.TooLarge != b.TooLarge || a.FormulasHidden != b.FormulasHidden)
                Note($"sheet {a.Name}/{a.Kind}/{a.Visible} -> {b.Name}/{b.Kind}/{b.Visible}");
            if (a.Used != b.Used)
                Note($"{a.Name}: used range {a.Used} -> {b.Used}");
            var cells = new Dictionary<long, TruthFile.Cell>(a.Cells.Count);
            foreach (var cell in a.Cells)
            {
                cells[((long)cell.Row << 14) | (uint)cell.Column] = cell;
                uncertain |= cell.Formula != null && Volatile().IsMatch(cell.Formula);
            }
            foreach (var cell in b.Cells)
            {
                var place = $"{a.Name}!{new FreeSlate.Xlsx.CellRef(cell.Row, cell.Column)}";
                if (!cells.Remove(((long)cell.Row << 14) | (uint)cell.Column, out var was))
                {
                    Note($"{place}: appeared with {Show(cell.Value)}");
                    continue;
                }
                if (!Equals(was.Value, cell.Value) && !(was.Value is string one && cell.Value is string other && Plain(one) == Plain(other)))
                    Note($"{place}: value {Show(was.Value)} -> {Show(cell.Value)}");
                if (Plain(was.Formula) != Plain(cell.Formula))
                    Note($"{place}: formula {ReadCheck.Short(was.Formula ?? "none")} -> {ReadCheck.Short(cell.Formula ?? "none")}");
                else if (Plain(was.Legacy) != Plain(cell.Legacy))
                    Note($"{place}: older formula {ReadCheck.Short(was.Legacy ?? "none")} -> {ReadCheck.Short(cell.Legacy ?? "none")}");
                if (was.Text != cell.Text && was.Text != null && cell.Text != null)
                    Note($"{place}: shows {ReadCheck.Short(was.Text)} -> {ReadCheck.Short(cell.Text)}");
            }
            foreach (var cell in cells.Values.Take(5))
                Note($"{a.Name}!{new FreeSlate.Xlsx.CellRef(cell.Row, cell.Column)}: is gone, was {Show(cell.Value)}");
        }
        if (!before.Names.Select(n => (n.Name, Plain(n.RefersTo), n.Visible)).SequenceEqual(after.Names.Select(n => (n.Name, Plain(n.RefersTo), n.Visible))))
            Note($"names {before.Names.Count} -> {after.Names.Count}: {ReadCheck.Short(string.Join("; ", before.Names.Except(after.Names).Concat(after.Names.Except(before.Names)).Take(3)))}");
        // What a calculation gives depends on the day and on chance where formulas ask for those.
        if (!uncertain)
        {
            var changes = before.Recalculated.ToDictionary(c => (c.Sheet, c.Row, c.Column), c => c.Value);
            foreach (var change in after.Recalculated)
            {
                var place = $"sheet {change.Sheet} {new FreeSlate.Xlsx.CellRef(change.Row, change.Column)}";
                if (!changes.Remove((change.Sheet, change.Row, change.Column), out var was))
                    Note($"{place}: calculates to {Show(change.Value)}, kept its value before");
                else if (!Equals(was, change.Value) && !(was is string one && change.Value is string other && Plain(one) == Plain(other)))
                    Note($"{place}: calculates to {Show(change.Value)}, before to {Show(was)}");
            }
            foreach (var (key, value) in changes.Take(5))
                Note($"sheet {key.Sheet} {new FreeSlate.Xlsx.CellRef(key.Row, key.Column)}: keeps its value, calculated to {Show(value)} before");
        }
        return notes;
    }
}
