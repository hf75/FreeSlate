using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

// The first steps of a query as Excel writes them for what it is made of ("Get Data").
public sealed partial class WorkbookQueries
{
    /// <summary>
    /// Makes a query of a table of the workbook ("From Table/Range"): the step with the table and one with the types its values
    /// have. The query is called like the table and loads nowhere yet.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <param name="name">The name of the query; null for that of the table, with a number in brackets where it is taken.</param>
    public Query AddFromTable(Table table, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (table.Sheet.Workbook != book)
            throw new ArgumentException("The table belongs to another workbook.", nameof(table));
        return Begun(name ?? Usable(table.Name), $"Excel.CurrentWorkbook(){{[Name={MWriter.TextText(table.Name)}]}}[Content]", null);
    }

    /// <summary>
    /// Makes a query of a named range: its first row gives the names of the columns, as in Excel, whose types are told from the
    /// values. For cells without a name Excel makes a table first (<see cref="Worksheet.AddTable(string, string?, bool)"/>, then <see cref="AddFromTable"/>).
    /// </summary>
    /// <param name="range">The name of the range.</param>
    /// <param name="name">The name of the query; null for that of the range.</param>
    /// <param name="hasHeaders">Whether the first row holds names.</param>
    /// <exception cref="InvalidOperationException">The workbook has no such name.</exception>
    public Query AddFromName(string range, string? name = null, bool hasHeaders = true)
    {
        ArgumentNullException.ThrowIfNull(range);
        if (book.Names[range] is not { } known)
            throw new InvalidOperationException($"The workbook has no name {range}.");
        return Begun(name ?? Usable(known.Name), $"Excel.CurrentWorkbook(){{[Name={MWriter.TextText(known.Name)}]}}[Content]", hasHeaders);
    }

    /// <summary>
    /// Makes a query of a file of texts parted by a delimiter ("From Text/CSV"): the file, its first row as names of the columns
    /// where it looks like that, and the types of the columns. The sources of the workbook's connections give the file.
    /// </summary>
    /// <param name="path">The path of the file.</param>
    /// <param name="name">The name of the query; null for that of the file.</param>
    /// <param name="delimiter">What parts the columns; null for what the first lines show.</param>
    /// <param name="codePage">The code page of the file; null for what its bytes show: UTF-8 or UTF-16, else Windows' Latin letters.</param>
    /// <param name="hasHeaders">Whether the first row holds names; null for what it looks like: names where it holds only texts and a row beneath it does not.</param>
    /// <param name="cancel">Ends it: nothing is changed then.</param>
    /// <exception cref="InvalidOperationException">Nobody gives the file.</exception>
    public async Task<Query> AddFromTextAsync(string path, string? name = null, string? delimiter = null, int? codePage = null, bool? hasHeaders = null, CancellationToken cancel = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        if (name != null)
            Check(name);
        byte[] bytes;
        try
        {
            bytes = await Host.ReadFile(path, cancel).ConfigureAwait(true);
        }
        catch (Exception error) when (error is IOException or MException or UnauthorizedAccessException)
        {
            throw new InvalidOperationException($"The file {path} cannot be read. {error.Message}", error);
        }
        var (file, looks) = Parted($"File.Contents({MWriter.TextText(path)})", bytes, delimiter, codePage);
        return await Asked(name ?? Usable(NameOf(path)), file, null, hasHeaders, looks, cancel).ConfigureAwait(true);
    }

    /// <summary>The step that reads a file of texts, and whether it can have a row of names.</summary>
    static (string Step, bool Looks) Parted(string file, byte[] bytes, string? delimiter, int? codePage)
    {
        var code = codePage ?? CodeOf(bytes);
        var start = Start(bytes, code);
        delimiter ??= DelimiterOf(start);
        var columns = Math.Max(1, start.Take(200).Select(l => Parts(l, delimiter)).DefaultIfEmpty(1).Max());
        var quotes = start.Take(200).Any(l => l.Count(c => c == '"') % 2 != 0) ? "Csv" : "None";
        return ($"Csv.Document({file},[Delimiter={MWriter.TextText(delimiter)}, Columns={Said(columns)}, Encoding={Said(code)}, QuoteStyle=QuoteStyle.{quotes}])", delimiter.Length > 0 && start.Count > 1);
    }

    /// <summary>Does what <see cref="AddFromTextAsync"/> does and waits for it.</summary>
    public Query AddFromText(string path, string? name = null, string? delimiter = null, int? codePage = null, bool? hasHeaders = null) => Refreshing.Wait(() => AddFromTextAsync(path, name, delimiter, codePage, hasHeaders));

    /// <summary>
    /// Makes a query of a sheet, a table or a named range of another workbook ("From Workbook"): the file, the step into it
    /// (Sheet1_Sheet), for sheets and ranges the first row as names of the columns, and the types.
    /// </summary>
    /// <param name="path">The path of the file.</param>
    /// <param name="item">The name of the sheet, table or range; null for the list of all of them, with which the query ends then.</param>
    /// <param name="kind">What the item is: "Sheet", "Table" or "DefinedName", as the column Kind of the list says.</param>
    /// <param name="name">The name of the query; null for that of the item.</param>
    /// <param name="hasHeaders">Whether the first row of a sheet or range holds names.</param>
    /// <param name="cancel">Ends it: nothing is changed then.</param>
    public Task<Query> AddFromWorkbookAsync(string path, string? item, string kind = "Sheet", string? name = null, bool hasHeaders = true, CancellationToken cancel = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        ArgumentException.ThrowIfNullOrEmpty(kind);
        if (name != null)
            Check(name);
        var file = $"Excel.Workbook(File.Contents({MWriter.TextText(path)}), null, true)";
        if (item == null)
            return Task.FromResult(Written(name ?? Usable(NameOf(path)), file, null));
        return Asked(name ?? Usable(item), file, ($"{item}_{kind}", $"{{[Item={MWriter.TextText(item)},Kind={MWriter.TextText(kind)}]}}[Data]"), kind == "Table" ? false : hasHeaders, false, cancel);
    }

    /// <summary>Does what <see cref="AddFromWorkbookAsync"/> does and waits for it.</summary>
    public Query AddFromWorkbook(string path, string? item, string kind = "Sheet", string? name = null, bool hasHeaders = true) => Refreshing.Wait(() => AddFromWorkbookAsync(path, item, kind, name, hasHeaders));

    /// <summary>
    /// Makes a query of a page of a PDF or of a table on it ("From PDF"): the file, the step into it, its first row as names of
    /// the columns where it looks like that, and the types.
    /// </summary>
    /// <param name="path">The path of the file.</param>
    /// <param name="item">What the column Id of the list says: "Table001" or "Page001"; null for the list, with which the query ends then.</param>
    /// <param name="name">The name of the query; null for that of the item.</param>
    /// <param name="hasHeaders">Whether the first row holds names; null for what it looks like, as with texts.</param>
    /// <param name="cancel">Ends it: nothing is changed then.</param>
    public Task<Query> AddFromPdfAsync(string path, string? item, string? name = null, bool? hasHeaders = null, CancellationToken cancel = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        if (name != null)
            Check(name);
        var file = $"Pdf.Tables(File.Contents({MWriter.TextText(path)}), [Implementation=\"1.3\"])";
        return item == null ? Task.FromResult(Written(name ?? Usable(NameOf(path)), file, null))
            : Asked(name ?? Usable(item), file, (item, $"{{[Id={MWriter.TextText(item)}]}}[Data]"), hasHeaders, true, cancel);
    }

    /// <summary>Does what <see cref="AddFromPdfAsync"/> does and waits for it.</summary>
    public Query AddFromPdf(string path, string? item, string? name = null, bool? hasHeaders = null) => Refreshing.Wait(() => AddFromPdfAsync(path, item, name, hasHeaders));

    /// <summary>Makes a query with the files of a folder and the folders in it ("From Folder"): a row for each with its content, name and dates.</summary>
    /// <param name="path">The path of the folder.</param>
    /// <param name="name">The name of the query; null for that of the folder.</param>
    public Query AddFromFolder(string path, string? name = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        var folder = path.TrimEnd('\\', '/');
        return Written(name ?? Usable(folder[(folder.LastIndexOfAny(['\\', '/']) + 1)..]), $"Folder.Files({MWriter.TextText(path)})", null);
    }

    /// <summary>
    /// Makes a query of texts somebody types ("Enter Data"): the formula holds them, and the columns get the types they look like.
    /// </summary>
    /// <param name="columns">The names of the columns.</param>
    /// <param name="rows">The rows, each with a text or null for every column.</param>
    /// <param name="name">The name of the query; null for "Table", with a number where it is taken.</param>
    public Query AddFromValues(IReadOnlyList<string> columns, IReadOnlyList<IReadOnlyList<string?>> rows, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(rows);
        if (columns.Count == 0 || columns.Distinct(StringComparer.Ordinal).Count() != columns.Count)
            throw new ArgumentException("The columns need names, each another.", nameof(columns));
        if (rows.FirstOrDefault(r => r.Count != columns.Count) is { } other)
            throw new ArgumentException($"A row has {Said(other.Count)} values and not {Said(columns.Count)}.", nameof(rows));
        // The rows as JSON, packed, as the editor writes them, which can open its dialog with them again.
        var said = new StringBuilder("[").AppendJoin(',', rows.Select(r => $"[{string.Join(',', r.Select(Quoted))}]")).Append(']');
        var packed = new MemoryStream();
        using (var deflate = new DeflateStream(packed, CompressionLevel.Optimal, leaveOpen: true))
            deflate.Write(Encoding.UTF8.GetBytes(said.ToString()));
        var kinds = string.Join(", ", columns.Select(c => $"{MashupNames.Text(c)} = _t"));
        return Begun(name ?? Numbered(book.Culture.Language.Name == "de" ? "Tabelle" : "Table"),
            $"Table.FromRows(Json.Document(Binary.Decompress(Binary.FromText(\"{Convert.ToBase64String(packed.GetBuffer(), 0, (int)packed.Length)}\", BinaryEncoding.Base64), Compression.Deflate)), let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [{kinds}])", null);

        static string Quoted(string? text)
        {
            if (text == null)
                return "null";
            var made = new StringBuilder("\"");
            foreach (var c in text)
                _ = c is '"' or '\\' ? made.Append('\\').Append(c) : c < ' ' ? made.Append(CultureInfo.InvariantCulture, $"\\u{(int)c:x4}") : made.Append(c);
            return made.Append('"').ToString();
        }
    }

    /// <summary>Makes a query that goes on where another ends ("Reference").</summary>
    public Query AddReference(Query query, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Written(name ?? Numbered(query.Name), MashupNames.Text(query.Name), null);
    }

    /// <summary>Copies a query with all its steps ("Duplicate"). The copy loads nowhere yet.</summary>
    public Query Duplicate(Query query, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Add(name ?? Numbered(query.Name), query.Formula, query.Description is { Length: > 0 } said ? said : null);
    }

    // --- What they are made with -------------------------------------------------------------------------------------------

    static string Said(int number) => number.ToString(CultureInfo.InvariantCulture);

    string SourceWord => book.Culture.Language.Name == "de" ? "Quelle" : "Source";

    /// <summary>A query of one step, or of two.</summary>
    Query Written(string name, string source, (string Name, string Into)? next)
    {
        var text = $"let\r\n    {SourceWord} = {source}";
        var last = SourceWord;
        if (next is { } step)
        {
            last = MashupNames.Text(step.Name);
            text += $",\r\n    {last} = {SourceWord}{step.Into}";
        }
        return Add(name, $"{text}\r\nin\r\n    {last}");
    }

    /// <summary>A query of something in this workbook, with the types of its columns.</summary>
    /// <param name="hasHeaders">Whether the first row holds the names; null for a table, which has them.</param>
    Query Begun(string name, string source, bool? hasHeaders) => Refreshing.Wait(() => Asked(name, source, null, hasHeaders ?? false, false, default));

    /// <summary>A query with the steps that follow the source: headers and types, as far as the source gives a table now.</summary>
    /// <param name="hasHeaders">Whether the first row holds the names; null for what it looks like.</param>
    /// <param name="looks">Whether it can look like that at all.</param>
    /// <param name="cancel">Ends it: the query is not there then.</param>
    /// <param name="types">Whether a step gives the columns the types their values have.</param>
    async Task<Query> Asked(string name, string source, (string, string)? next, bool? hasHeaders, bool looks, CancellationToken cancel, bool types = true)
    {
        Check(name);
        var query = Written(name, source, next);
        try
        {
            var editor = query.Edit();
            var table = await editor.LookAsync(null, cancel).ConfigureAwait(true);
            if (table is not { Kind: QueryResult.Table, Error: null })
                return query;
            if (hasHeaders ?? looks && LooksNamed(table))
            {
                editor.PromoteHeaders(detectTypes: false);
                await editor.LookAsync(null, cancel).ConfigureAwait(true);
            }
            if (types)
                editor.AddTypes();
            return query;
        }
        catch (OperationCanceledException)
        {
            if (query.Exists)
                query.Delete();
            throw;
        }
    }

    /// <summary>Whether the first row holds names: a different text in each cell, none of them a number or a date, where a row beneath it has another sort of value or the texts are of other lengths.</summary>
    static bool LooksNamed(QueryPreview table)
    {
        if (table.Rows.Count < 2)
            return false;
        var first = table.Rows[0];
        return first.All(c => c.Kind == QueryResult.Text && c.Text.Trim().Length > 0 && !char.IsAsciiDigit(c.Text.TrimStart('-', '+', ' ')[0])) && first.Select(c => c.Text).Distinct(StringComparer.OrdinalIgnoreCase).Count() == first.Count;
    }

    /// <summary>A name no query has: that asked for, or with the next number in brackets.</summary>
    string Numbered(string name)
    {
        var free = name;
        for (var n = 2; Array.Exists(All, q => string.Equals(q.Known, free, StringComparison.OrdinalIgnoreCase)); n++)
            free = $"{name} ({Said(n)})";
        return free;
    }

    /// <summary>A name a query can have: blanks for what it cannot.</summary>
    string Usable(string name)
    {
        var made = new string([.. name.Select(c => c is '.' or '"' || char.IsControl(c) ? ' ' : c)]).Trim();
        return Numbered(made.Length == 0 ? "Query1" : made);
    }

    static string NameOf(string path)
    {
        var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
        return name.LastIndexOf('.') is > 0 and var end ? name[..end] : name;
    }

    /// <summary>The code page some bytes are in: what a mark at the start says, UTF-8 where all of it can be that, else Latin letters.</summary>
    static int CodeOf(byte[] bytes)
    {
        if (bytes is [0xFF, 0xFE, ..])
            return 1200;
        if (bytes is [0xFE, 0xFF, ..])
            return 1201;
        return bytes.AsSpan().IndexOfAnyExceptInRange((byte)0, (byte)127) >= 0 && !(bytes is [0xEF, 0xBB, 0xBF, ..]) && !System.Text.Unicode.Utf8.IsValid(bytes) ? 1252 : 65001;
    }

    /// <summary>The first lines of a file.</summary>
    static List<string> Start(byte[] bytes, int code)
    {
        const int Most = 1 << 20;
        var part = bytes.AsSpan(0, Math.Min(bytes.Length, Most));
        var text = (TextCode.Of(code) ?? throw new InvalidOperationException($"There is no code page {Said(code)}.")).GetString(part).TrimStart('\uFEFF');
        var lines = new List<string>();
        using var reader = new StringReader(text);
        while (lines.Count < 1000 && reader.ReadLine() is { } line)
        {
            if (line.Length > 0)
                lines.Add(line);
        }
        return lines;
    }

    /// <summary>What parts the columns of a file: of the usual delimiters the one that is there as often in most lines; a comma where none is.</summary>
    static string DelimiterOf(List<string> lines)
    {
        var (best, most) = (",", 0.0);
        foreach (var delimiter in new[] { "\t", ";", ",", "|", ":", "=", " " })
        {
            var counts = lines.Take(200).Select(l => Parts(l, delimiter)).ToList();
            if (counts.Count == 0)
                break;
            var usual = counts.GroupBy(c => c).OrderByDescending(g => g.Count()).ThenByDescending(g => g.Key).First();
            // A colon, an equals sign and a blank stand in any text.
            var weight = (double)usual.Count() / counts.Count * (delimiter is ":" or "=" or " " ? 0.5 : 1);
            if (usual.Key > 1 && (usual.Count() * 2 > counts.Count) && weight > most)
                (best, most) = (delimiter, weight);
        }
        return best;
    }

    /// <summary>How many columns a line has.</summary>
    static int Parts(string line, string delimiter)
    {
        if (delimiter.Length == 0)
            return 1;
        var (parts, quoted) = (1, false);
        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] == '"')
                quoted = !quoted;
            else if (!quoted && string.CompareOrdinal(line, i, delimiter, 0, delimiter.Length) == 0)
                (parts, i) = (parts + 1, i + delimiter.Length - 1);
        }
        return parts;
    }
}
