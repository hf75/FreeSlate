using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Mashup.Syntax;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// The queries, the connections and the cells filled from outside of all workbooks of the collections. Everything the engine
/// tells of them is read, which changes no part of the file; all of it is changed, written and read again as what it was
/// with the changes, every other part the same; a refresh ends with rows or with the reason why there are none; and once it
/// is undone every part is again the one of the file. With --damage n the parts that say it are damaged n times in each
/// workbook, always in the same ways: the workbook is refused as damaged or read, and that soon.
/// </summary>
sealed partial class QueryCommand : ICheckCommand
{
    public string Name => "queries";

    public string Help => "queries [filter…] [--damage n] [--verbose]  the queries, connections and tables filled from outside of all workbooks, read, changed, refreshed and undone; queries excel: those the engine makes, opened and refreshed by Excel";

    public int Run(List<string> words, List<string> options)
    {
        if (words is ["excel", ..])
            return OperatingSystem.IsWindows() ? Excel(words[1..], options.Contains("--verbose")) : 1;
        var verbose = options.Contains("--verbose");
        var damage = options.Contains("--damage") && words.Count > 0 && int.TryParse(words[^1], NumberStyles.None, CultureInfo.InvariantCulture, out var times) ? times : 0;
        var names = Repo.Selected(damage > 0 ? words[..^1] : words);
        var (total, wrong, every, clock) = (new Counts(), new List<string>(), new object(), Stopwatch.StartNew());
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
        {
            var (found, said) = (new Counts(), new List<string>());
            try
            {
                var bytes = File.ReadAllBytes(Repo.File(name));
                if (!Concerned(bytes))
                    return;
                Check(bytes, Repo.Password(name), found, said, verbose ? line => Console.WriteLine($"  {name}: {line}") : null);
                if (damage > 0 && found.Books > 0)
                    Damage(bytes, damage, found, said);
            }
            catch (PasswordException)
            {
                // Two workbooks of the projects have passwords nobody tells.
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or FormatException)
            {
                said.Add("not opened: " + e.Message);
            }
            catch (Exception e)
            {
                said.Add("FAILED: " + e);
            }
            lock (every)
            {
                total.Add(found);
                wrong.AddRange(said.Select(s => $"{name}: {s}"));
            }
        });
        foreach (var line in wrong.Order(StringComparer.Ordinal))
            Console.WriteLine(line);
        Console.WriteLine($"queries: {total.Books} workbooks with {total.Queries} queries, {total.Connections} connections and {total.Tables} tables and ranges filled from outside; {total.Rows} refreshes gave rows, {total.Errors} a reason why not"
                          + (damage > 0 ? $"; {total.Damaged} damaged ones, {total.Refused} refused, the others read" : "") + $"; {wrong.Count} otherwise; {clock.Elapsed.TotalSeconds:F0} s");
        return wrong.Exists(w => w.Contains("FAILED", StringComparison.Ordinal)) ? 1 : 0;
    }

    sealed class Counts
    {
        public int Books, Queries, Connections, Tables, Rows, Errors, Damaged, Refused;

        public void Add(Counts other)
        {
            (Books, Queries, Connections, Tables) = (Books + other.Books, Queries + other.Queries, Connections + other.Connections, Tables + other.Tables);
            (Rows, Errors, Damaged, Refused) = (Rows + other.Rows, Errors + other.Errors, Damaged + other.Damaged, Refused + other.Refused);
        }
    }

    /// <summary>Whether a package has a part that tells of these; one that is encrypted is opened to know.</summary>
    static bool Concerned(byte[] bytes)
    {
        if (bytes is [0xD0, 0xCF, ..])
            return true;
        try
        {
            using var file = new ZipArchive(new MemoryStream(bytes));
            return file.Entries.Any(e => Telling(e.FullName) && (!e.FullName.StartsWith("customXml", StringComparison.OrdinalIgnoreCase) || Mashup(e)));
        }
        catch (InvalidDataException)
        {
            return false;
        }
    }

    static bool Telling(string part)
    {
        var name = part.TrimStart('/');
        return name.EndsWith("connections.xml", StringComparison.OrdinalIgnoreCase) || name.Contains("queryTables/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("customXml/item", StringComparison.OrdinalIgnoreCase) && !name.Contains("Props", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
    }

    static bool Mashup(ZipArchiveEntry entry)
    {
        using var part = entry.Open();
        var head = new byte[400];
        var read = part.ReadAtLeast(head, head.Length, throwOnEndOfStream: false);
        // The part is UTF-16, so every other byte is a zero.
        return Encoding.ASCII.GetString([.. head.Take(read).Where(b => b != 0)]).Contains("DataMashup", StringComparison.Ordinal);
    }

    static void Check(byte[] bytes, string? password, Counts found, List<string> said, Action<string>? tell)
    {
        using var book = Workbook.Open(bytes, password);
        if (book.Queries.Count == 0 && book.Connections.Count == 0 && book.Sheets.All(s => s.QueryTables.Count == 0))
            return;
        var before = Parts(book);
        var told = Tell(book);
        found.Books++;
        (found.Queries, found.Connections, found.Tables) = (book.Queries.Count, book.Connections.Count, book.Sheets.Sum(s => s.QueryTables.Count));
        Same(before, Parts(book), "reading changes", [], said);

        // Changed, written, read again.
        book.History.Begin("queries");
        Change(book);
        var changed = book.Package.Changes.Replaced.Keys.Concat(book.Package.Changes.Removed).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var now = Tell(book);
        if (now == told)
            said.Add("the changes change nothing");
        var written = book.ToArray();
        using (var again = Workbook.Open(written))
        {
            Differ(now, Tell(again), "read again", said);
            Same(before, Parts(again), "beside the changes", changed, said);
        }
        book.History.Undo();
        Differ(told, Tell(book), "undone", said);
        Same(before, Parts(book), "undone", [], said);

        // Refreshed: what reaches no source says so, and nothing is changed by it.
        using var cancel = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        try
        {
            foreach (var result in book.Refresh(new RefreshOptions { Step = "Refresh All" }, cancel.Token))
            {
                tell?.Invoke($"{result.Connection} into {result.Table}: {result.Rows} rows {result.Error}");
                if (result.Error == null)
                    found.Rows++;
                else
                    found.Errors++;
            }
        }
        catch (OperationCanceledException)
        {
            said.Add("the refresh took too long");
        }
        while (book.History.CanUndo)
            book.History.Undo();
        Same(before, Parts(book), "refreshed and undone", [], said);
    }

    /// <summary>A change to everything that can be changed.</summary>
    static void Change(Workbook book)
    {
        if (book.Queries.FirstOrDefault() is { } first)
        {
            first.Name += " renamed";
            first.Description += " changed";
            var step = first.Steps.LastOrDefault();
            if (step is { Name.Length: > 0 } && first.Steps.All(s => s.Name != "One more"))
                first.Steps.Add("One more", MashupNames.Text(step.Name));
            book.Queries.Add("Added", MashupNames.Text(first.Name)).Group = book.Queries.AddGroup("Folder", "Inside");
        }
        foreach (var connection in book.Connections.ToList())
        {
            connection.Name += " 2";
            connection.Description += " changed";
            (connection.RefreshOnOpen, connection.RefreshEvery, connection.RefreshWithAll) = (!connection.RefreshOnOpen, connection.RefreshEvery + 5, !connection.RefreshWithAll);
            if (connection.Text is { } text)
                (text.Comma, text.FirstRow) = (!text.Comma, text.FirstRow + 1);
            if (connection.Web is { } web)
                web.DatesAsText = !web.DatesAsText;
        }
        foreach (var table in book.Sheets.SelectMany(s => s.QueryTables))
        {
            table.Style = (RefreshStyle)(((int)table.Style + 1) % 3);
            (table.FillFormulas, table.FitColumns, table.InBackground) = (!table.FillFormulas, !table.FitColumns, !table.InBackground);
        }
    }

    // ---------------------------------------------------------------- what is told

    /// <summary>Everything the engine tells of a workbook's queries, connections and what they fill.</summary>
    static string Tell(Workbook book)
    {
        var text = new StringBuilder();
        void Line(FormattableString line) => text.Append(line.ToString(CultureInfo.InvariantCulture)).Append('\n');
        foreach (var query in book.Queries)
        {
            Line($"query {query.Name} in {query.Group} about {query.Description}: {(query.IsFunction ? "function" : "")} {query.Parameter} uses {string.Join(',', query.Uses)} used by {string.Join(',', query.UsedBy)}");
            Line($"  {query.Formula}");
            foreach (var step in query.Steps)
                Line($"  step {step.Name} = {step.Formula}");
            Line($"  {query.LastResult} {query.LastLoaded:O} {query.LastRows} {query.LastErrors} {query.LastError} {string.Join(',', query.LastColumns.Select(c => $"{c.Name} {c.Type}"))}");
            Line($"  loads into {string.Join(',', query.Tables)}");
        }
        Line($"groups {string.Join(',', book.Queries.Groups.Select(g => $"{g}: {g.Description}"))} privacy {book.Queries.IgnorePrivacy}");
        foreach (var one in book.Connections)
        {
            Line($"connection {one.Name} about {one.Description}: {one.Kind} {one.ConnectionString} password {one.HasPassword}/{one.SavePassword} {one.CommandKind} {one.Command}");
            Line($"  on opening {one.RefreshOnOpen} every {one.RefreshEvery} background {one.InBackground} open {one.KeepOpen} with all {one.RefreshWithAll} {one.Credentials} {one.SignOnId} {one.ConnectionFile} {one.AlwaysUseConnectionFile} {one.SourceFile} {one.Query?.Name}");
            if (one.Text is { } file)
                Line($"  text {file.File} {file.Delimited} {file.Tab}{file.Space}{file.Comma}{file.Semicolon}{file.Other} {file.Joined} {file.Quote} {file.FirstRow} {file.CodePage} {file.DecimalSeparator} {file.ThousandsSeparator} {file.AskForFile} {string.Join(',', file.Types)} {string.Join(',', file.Widths)}");
            if (one.Web is { } page)
                Line($"  page {page.Address} {page.Post} {page.TablesOnly} {string.Join(',', page.Tables)} {page.Formats} {page.SplitPreformatted} {page.Joined} {page.DatesAsText}");
            foreach (var parameter in one.Parameters)
                Line($"  parameter {parameter.Name} {parameter.Source} {parameter.Prompt} {parameter.Value} {parameter.Cell} {parameter.SqlType} {parameter.RefreshOnChange}");
        }
        foreach (var table in book.Sheets.SelectMany(s => s.QueryTables))
        {
            Line($"filled {table} {table.Name} by {table.Connection?.Name} {table.Query?.Name} table {table.Table?.Name}: {table.Headers} {table.RowNumbers} {table.FillFormulas} {table.KeepFormats} {table.KeepColumns} {table.FitColumns}");
            Line($"  {table.SaveData} {table.RefreshOnOpen} {table.InBackground} {table.RefreshAllowed} {table.Style} {table.Parameters.Count}");
        }
        return text.ToString();
    }

    static void Differ(string wanted, string got, string when, List<string> said)
    {
        if (wanted == got)
            return;
        var (a, b) = (wanted.Split('\n'), got.Split('\n'));
        var at = Enumerable.Range(0, Math.Max(a.Length, b.Length)).First(i => a.ElementAtOrDefault(i) != b.ElementAtOrDefault(i));
        said.Add($"{when}: {Short(b.ElementAtOrDefault(at))} instead of {Short(a.ElementAtOrDefault(at))}");
    }

    static string Short(string? text) => text == null ? "nothing" : text.Length <= 160 ? text : text[..160] + "…";

    static Dictionary<string, byte[]> Parts(Workbook book) => book.PartNames.ToDictionary(p => p, p => book.ReadPart(p)!, StringComparer.OrdinalIgnoreCase);

    static void Same(Dictionary<string, byte[]> wanted, Dictionary<string, byte[]> got, string when, HashSet<string> but, List<string> said)
    {
        foreach (var (part, bytes) in wanted)
        {
            if (but.Contains(part))
                continue;
            if (!got.TryGetValue(part, out var now))
                said.Add($"{when}: {part} is gone");
            else if (!bytes.AsSpan().SequenceEqual(now))
                said.Add($"{when}: {part} is another");
        }
        foreach (var part in got.Keys.Where(p => !wanted.ContainsKey(p) && but.Count == 0))
            said.Add($"{when}: {part} is new");
    }

    // ---------------------------------------------------------------- damage

    /// <summary>Damages the parts that tell of queries again and again, always in the same ways.</summary>
    static void Damage(byte[] bytes, int times, Counts found, List<string> said)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using (var package = OpcPackage.Open(bytes))
        {
            foreach (var part in package.PartNames.Where(Telling))
                parts[part] = package.ReadBytes(part);
        }
        var random = new Random(bytes.Length);
        var names = parts.Keys.Order(StringComparer.Ordinal).ToList();
        for (var i = 0; i < times; i++)
        {
            var name = names[i % names.Count];
            var how = i / names.Count % 5;
            var made = how switch
            {
                0 => Cut(parts[name], random),
                1 => Changed(parts[name], random, 1),
                2 => Changed(parts[name], random, 8),
                3 => Numbers(parts[name], random),
                _ => Inside(parts[name], random),
            };
            var clock = Stopwatch.StartNew();
            found.Damaged++;
            try
            {
                using var book = Workbook.Open(Replaced(bytes, name, made));
                _ = Tell(book);
                Change(book);
                _ = book.ToArray();
            }
            catch (Exception e) when (e is InvalidDataException or FormatException or InvalidOperationException or NotSupportedException or System.Xml.XmlException)
            {
                found.Refused++;
            }
            catch (Exception e)
            {
                said.Add($"FAILED damaged ({name}, way {how}, {i}): {e}");
            }
            if (clock.Elapsed.TotalSeconds > 5)
                said.Add($"FAILED damaged ({name}, way {how}, {i}): took {clock.Elapsed.TotalSeconds:0} s");
        }
    }

    static byte[] Cut(byte[] part, Random random) => part[..random.Next(part.Length)];

    static byte[] Changed(byte[] part, Random random, int count)
    {
        var made = (byte[])part.Clone();
        for (var i = 0; i < count; i++)
            made[random.Next(made.Length)] = (byte)random.Next(256);
        return made;
    }

    /// <summary>A number of the part is another: none, a negative one, one too large for its kind.</summary>
    static byte[] Numbers(byte[] part, Random random)
    {
        var wide = part is [0xFF, 0xFE, ..];
        var text = wide ? Encoding.Unicode.GetString(part) : Encoding.UTF8.GetString(part);
        var places = new List<(int At, int Length)>();
        for (var i = 1; i < text.Length; i++)
        {
            if (text[i - 1] != '"' || !char.IsAsciiDigit(text[i]))
                continue;
            var end = i;
            while (end < text.Length && char.IsAsciiDigit(text[end]))
                end++;
            if (end < text.Length && text[end] == '"')
                places.Add((i, end - i));
        }
        if (places.Count == 0)
            return Changed(part, random, 3);
        var (at, length) = places[random.Next(places.Count)];
        string[] others = ["", "-1", "0", "2147483647", "4294967295", "99999999999999999999", "x", "1.5"];
        text = text[..at] + others[random.Next(others.Length)] + text[(at + length)..];
        return wide ? Encoding.Unicode.GetBytes(text) : Encoding.UTF8.GetBytes(text);
    }

    /// <summary>Of the queries the binary that stands in the part as text is damaged, of other parts a piece is there twice.</summary>
    static byte[] Inside(byte[] part, Random random)
    {
        var wide = part is [0xFF, 0xFE, ..];
        var text = wide ? Encoding.Unicode.GetString(part) : Encoding.UTF8.GetString(part);
        var (open, close) = (text.IndexOf('>', Math.Max(text.IndexOf("<DataMashup", StringComparison.Ordinal), 0)) + 1, text.LastIndexOf("</", StringComparison.Ordinal));
        if (!text.Contains("<DataMashup", StringComparison.Ordinal) || close <= open)
        {
            var from = random.Next(part.Length);
            var piece = part[from..Math.Min(part.Length, from + random.Next(200))];
            return [.. part[..from], .. piece, .. part[from..]];
        }
        var inner = Convert.FromBase64String(text[open..close]);
        switch (random.Next(4))
        {
            case 0:
                inner = inner[..random.Next(inner.Length)];
                break;
            case 1:
                // The lengths and versions the binary begins with.
                BitConverter.TryWriteBytes(inner.AsSpan(random.Next(3) * 4), random.Next(3) switch { 0 => -1, 1 => int.MaxValue, _ => random.Next(1 << 14) });
                break;
            case 2:
                // The lengths behind the package.
                var after = 8 + BitConverter.ToInt32(inner, 4);
                if (after is > 0 && after + 4 <= inner.Length)
                    BitConverter.TryWriteBytes(inner.AsSpan(after), random.Next(3) switch { 0 => -1, 1 => int.MaxValue, _ => random.Next(1 << 14) });
                break;
            default:
                inner = Changed(inner, random, 4);
                break;
        }
        text = text[..open] + Convert.ToBase64String(inner) + text[close..];
        return wide ? [0xFF, 0xFE, .. Encoding.Unicode.GetBytes(text.TrimStart('\uFEFF'))] : Encoding.UTF8.GetBytes(text);
    }

    /// <summary>The file with another part in place of one.</summary>
    static byte[] Replaced(byte[] bytes, string part, byte[] made)
    {
        using var stream = new MemoryStream();
        using (var from = new ZipArchive(new MemoryStream(bytes)))
        using (var to = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in from.Entries.Where(e => e.FullName.Length > 0 && e.FullName[^1] != '/'))
            {
                using var target = to.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                if (string.Equals("/" + entry.FullName.TrimStart('/'), part, StringComparison.OrdinalIgnoreCase))
                {
                    target.Write(made);
                    continue;
                }
                using var source = entry.Open();
                source.CopyTo(target);
            }
        }
        return stream.ToArray();
    }
}
