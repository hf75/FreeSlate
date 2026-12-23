using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

/// <summary>
/// The engine's pivot tables held against Excel's (XlsxCheck pivot [part] [filter…]). The parts, in the order they were
/// built: model (the corpus's pivot tables read, kept byte for byte, written anew and read back the same), layout,
/// refresh, api, getpivotdata and looks.
/// </summary>
public static partial class PivotCheck
{
    static readonly string[] Parts = ["model", "layout", "refresh", "api", "getpivotdata", "looks"];

    /// <summary>Where the engine's results go for Excel to open them (pivottruth saved).</summary>
    static string Results => Path.Combine(Repo.Artifacts, "pivot", "engine");

    public static int Run(List<string> args, bool verbose, bool list)
    {
        var parts = args.Where(a => Parts.Contains(a)).ToList();
        var filters = args.Where(a => !Parts.Contains(a)).ToList();
        if (parts.Count == 0)
            parts = [.. Parts];
        var failed = 0;
        foreach (var part in parts)
        {
            failed += part switch
            {
                "model" => Model(filters, verbose, list),
                "layout" => Layout(filters, verbose),
                "refresh" => Refresh(filters, verbose),
                "api" => Api(filters, verbose),
                "looks" => Looks(filters, verbose),
                _ => GetPivotData(filters),
            };
        }
        return failed == 0 ? 0 : 1;
    }

    // ------------------------------------------------------------------------------------------------------------
    // model

    /// <summary>
    /// Each corpus workbook with pivot tables: read by the engine (caches, records, tables, fields, items, data fields);
    /// saved unchanged with its pivot parts byte for byte; written anew (every definition and the records) and read back
    /// to the same model and the same facts. The workbooks written anew go to artifacts for Excel to open.
    /// </summary>
    static int Model(List<string> filters, bool verbose, bool list)
    {
        var books = PivotCorpus.Books(filters);
        var folder = Path.Combine(Results, "model");
        Directory.CreateDirectory(folder);
        int read = 0, refused = 0, failed = 0, caches = 0, tables = 0, records = 0, kept = 0, notKept = 0, same = 0, different = 0;
        foreach (var (name, skip) in books)
        {
            if (list)
                Console.WriteLine($"  {name}{(skip != null ? " (" + skip + ")" : "")}");
            byte[] bytes;
            try
            {
                bytes = File.ReadAllBytes(Repo.File(name));
            }
            catch (IOException)
            {
                continue;
            }
            var password = Repo.Password(name);
            try
            {
                string described;
                using (var book = Workbook.Open(bytes, password))
                {
                    described = Describe(book, ref caches, ref tables, ref records);
                    read++;
                    if (password != null)
                        continue;
                    var saved = book.ToArray();
                    if (PivotPartsDiffer(bytes, saved) is { } changed)
                    {
                        notKept++;
                        Console.WriteLine($"  {name}: saved unchanged, {changed} is not the same");
                    }
                    else
                        kept++;
                }
                using (var book = Workbook.Open(bytes, password))
                {
                    foreach (var cache in book.PivotCaches)
                        cache.Rewrite();
                    foreach (var table in book.PivotTables)
                        table.Rewrite();
                    var rewritten = book.ToArray();
                    using var again = Workbook.Open(rewritten);
                    int c = 0, t = 0, r = 0;
                    var after = Describe(again, ref c, ref t, ref r);
                    var factsBefore = JsonSerializer.Serialize(PivotFacts.Read(bytes, hashTexts: true), PivotFacts.Json);
                    var factsAfter = JsonSerializer.Serialize(PivotFacts.Read(rewritten, hashTexts: true), PivotFacts.Json);
                    if (after != described || factsAfter != factsBefore)
                    {
                        different++;
                        Console.WriteLine($"  {name}: written anew, read back otherwise: {FirstDifference(after != described ? (described, after) : (factsBefore, factsAfter))}");
                    }
                    else
                    {
                        same++;
                        if (skip == null)
                            Keep(Path.Combine(folder, PivotCorpus.FileName(name)), rewritten);
                    }
                }
            }
            catch (Exception e) when (e is InvalidDataException or FormatException)
            {
                refused++;
                if (verbose)
                    Console.WriteLine($"  {name}: refused: {e.Message}");
            }
            catch (Exception e)
            {
                failed++;
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}");
                if (verbose)
                    Console.WriteLine(e.StackTrace);
            }
        }
        Console.WriteLine($"pivot model: {books.Count} workbooks with pivot tables: {read} read ({caches} caches, {tables} tables, {records} records), {refused} refused as damaged, {failed} failed");
        Console.WriteLine($"  saved unchanged: {kept} with their pivot parts byte for byte, {notKept} not");
        Console.WriteLine($"  written anew: {same} read back the same, {different} otherwise");
        var excel = ExcelOpened(folder);
        return failed + notKept + different + excel;
    }

    /// <summary>
    /// What Excel found opening the engine's results (pivottruth saved writes it beside them): those it opened without
    /// repair, those it repaired, and those it could not open, as it could not open the corpus's workbook either.
    /// </summary>
    static int ExcelOpened(string folder)
    {
        int opened = 0, repaired = 0, notOriginal = 0, failed = 0, unasked = 0;
        foreach (var file in Directory.GetFiles(folder, "*.xlsx"))
        {
            var answer = Path.ChangeExtension(file, ".excel.json");
            if (!File.Exists(answer) || File.GetLastWriteTimeUtc(answer) < File.GetLastWriteTimeUtc(file))
            {
                unasked++;
                continue;
            }
            var node = System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(answer))!;
            if (node["error"] != null)
            {
                var original = Path.Combine(Repo.Corpus, "questions", "pivot", "corpus", Path.GetFileName(file) + ".json");
                if (File.Exists(original) && System.Text.Json.Nodes.JsonNode.Parse(File.ReadAllText(original))?["error"] != null)
                    notOriginal++;
                else
                {
                    failed++;
                    Console.WriteLine($"  {Path.GetFileName(file)}: Excel did not open it: {node["error"]}");
                }
            }
            else if (node["errors"] is System.Text.Json.Nodes.JsonArray errors && errors.Any(e => e?.ToString().StartsWith("repaired", StringComparison.Ordinal) == true))
            {
                repaired++;
                Console.WriteLine($"  {Path.GetFileName(file)}: Excel repaired it");
            }
            else
                opened++;
        }
        if (opened + repaired + notOriginal + failed + unasked > 0)
            Console.WriteLine($"  opened by Excel: {opened} without repair, {repaired} repaired, {failed} not opened, {notOriginal} not opened as the original is not; {unasked} not asked yet (pivottruth saved)");
        return repaired + failed;
    }

    /// <summary>Everything the engine reads of a workbook's pivot caches and tables, as lines of text.</summary>
    static string Describe(Workbook book, ref int caches, ref int tables, ref int records)
    {
        var text = new StringBuilder();
        foreach (var cache in book.PivotCaches)
        {
            caches++;
            text.Append("cache ").Append(cache.Id).Append(' ').Append(cache.SourceKind).Append(' ').Append(cache.Source).Append(' ')
                .Append(cache.RefreshOnLoad).Append(' ').Append(cache.SaveData).Append('\n');
            foreach (var field in cache.Fields)
            {
                text.Append("  field ").Append(field.Name).Append(" db=").Append(field.IsDatabaseField).Append(" f=").Append(field.Formula)
                    .Append(" fmt=").Append(field.NumberFormatId).Append(" items=").Append(string.Join("|", field.Items)).Append('\n');
                if (field.Group is { } group)
                {
                    text.Append("    group ").Append(group.By).Append(" base=").Append(group.BaseField).Append(" par=").Append(group.ParentField)
                        .Append(' ').Append(group.Start.ToString("R", CultureInfo.InvariantCulture)).Append(' ').Append(group.End.ToString("R", CultureInfo.InvariantCulture))
                        .Append(' ').Append(group.Interval.ToString("R", CultureInfo.InvariantCulture)).Append(' ').Append(group.AutoStart).Append(group.AutoEnd)
                        .Append(" items=").Append(string.Join("|", group.Items)).Append(" discrete=").Append(string.Join(",", group.Discrete)).Append('\n');
                }
            }
            var count = cache.RecordCount;
            records += count;
            text.Append("  records ").Append(count).Append('\n');
            for (var r = 0; r < count; r++)
            {
                text.Append("   ");
                for (var f = 0; f < cache.Fields.Count; f++)
                    text.Append(' ').Append(cache.Value(r, f));
                text.Append('\n');
            }
        }
        foreach (var table in book.PivotTables)
        {
            tables++;
            text.Append("table ").Append(table.Sheet.Name).Append(' ').Append(table.Name).Append(' ').Append(table.Location).Append(' ').Append(table.TableRange)
                .Append(' ').Append(table.FirstHeaderRow).Append(table.FirstDataRow).Append(table.FirstDataColumn).Append(" cache=").Append(table.CacheOrNull?.Id)
                .Append(" grand=").Append(table.RowGrandTotals).Append(table.ColumnGrandTotals).Append(" dataOnRows=").Append(table.DataOnRows)
                .Append(" captions=").Append(table.GrandTotalCaption).Append('|').Append(table.RowHeaderCaption).Append('|').Append(table.ColumnHeaderCaption)
                .Append('|').Append(table.ErrorCaption).Append(table.ShowErrorCaption).Append('|').Append(table.MissingCaption).Append(table.ShowMissingCaption)
                .Append(" indent=").Append(table.CompactRowIndent).Append('\n');
            text.Append("  rows ").Append(string.Join(",", table.RowFields.Select(f => f.Index))).Append(" columns ").Append(string.Join(",", table.ColumnFields.Select(f => f.Index)))
                .Append(" pages ").Append(string.Join(",", table.PageFields.Select(f => f.Index))).Append('\n');
            foreach (var field in table.Fields)
            {
                text.Append("  field ").Append(field.Index).Append(' ').Append(field.Caption).Append(' ').Append(field.Orientation).Append(field.Position)
                    .Append(field.IsDataField ? " data" : "").Append(" sub=").Append(field.AutomaticSubtotal).Append(string.Join(",", field.Subtotals))
                    .Append(" sort=").Append(field.SortOrder).Append(" items=")
                    .Append(string.Join("|", field.Items.Select(i => i.CacheIndex + ":" + i.Value + (i.Visible ? "" : ",h") + (i.ShowDetail ? "" : ",sd") + (i.Missing ? ",m" : "") + (i.IsCalculated ? ",f" : ""))))
                    .Append('\n');
            }
            foreach (var data in table.DataFields)
            {
                text.Append("  data ").Append(data.Caption).Append(' ').Append(data.SourceField.Index).Append(' ').Append(data.Function).Append(' ').Append(data.ShowAs)
                    .Append(' ').Append(data.BaseField?.Index).Append(' ').Append(data.NumberFormat).Append('\n');
            }
        }
        return text.ToString();
    }

    /// <summary>The first pivot part (or relationships of one) whose bytes differ between two files; null where none does.</summary>
    static string? PivotPartsDiffer(byte[] before, byte[] after)
    {
        var first = Entries(before);
        var second = Entries(after);
        foreach (var (name, bytes) in first)
        {
            if (!second.TryGetValue(name, out var other))
                return name + " (gone)";
            if (!bytes.AsSpan().SequenceEqual(other))
                return name;
        }
        foreach (var name in second.Keys)
        {
            if (!first.ContainsKey(name))
                return name + " (new)";
        }
        return null;
    }

    /// <summary>Writes a result for Excel to open where it is new or its parts differ from those of the one there (whose answer then stays).</summary>
    static void Keep(string path, byte[] file)
    {
        if (File.Exists(path))
        {
            var before = Entries(File.ReadAllBytes(path), all: true);
            var after = Entries(file, all: true);
            if (before.Count == after.Count && before.All(e => after.TryGetValue(e.Key, out var other) && e.Value.AsSpan().SequenceEqual(other)))
                return;
        }
        File.WriteAllBytes(path, file);
    }

    static Dictionary<string, byte[]> Entries(byte[] file, bool all = false)
    {
        var entries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName.Replace('\\', '/');
            if (!all && !name.Contains("pivotTables/", StringComparison.OrdinalIgnoreCase) && !name.Contains("pivotCache/", StringComparison.OrdinalIgnoreCase))
                continue;
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            entries[name] = buffer.ToArray();
        }
        return entries;
    }

    /// <summary>The first line two texts differ in, both ways.</summary>
    static string FirstDifference((string Before, string After) texts)
    {
        var a = texts.Before.Split('\n');
        var b = texts.After.Split('\n');
        for (var i = 0; i < Math.Max(a.Length, b.Length); i++)
        {
            var x = i < a.Length ? a[i] : "(none)";
            var y = i < b.Length ? b[i] : "(none)";
            if (x != y)
                return $"line {i + 1}: {Short(x)} / {Short(y)}";
        }
        return "(the same?)";
    }

    static string Short(string text) => text.Length > 160 ? text[..160] + "…" : text;
}
