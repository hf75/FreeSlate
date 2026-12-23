using System.Collections.Concurrent;
using System.Diagnostics;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace XlsxCheck.Checks;

/// <summary>
/// Saves every workbook two ways and reads the results back. Saved untouched, the file has to hold the parts it was
/// read from, byte for byte. With every sheet written anew from its cells, the workbook has to read back as the same
/// workbook: every cell with its value, formula and format, every row with what it is given, the arrays and data
/// tables, and everything else each sheet part said; and writing that once more has to give the same bytes again.
/// Whatever the engine does not act on (a VBA project, queries, the data model, controls, signatures, any part that is
/// no sheet) has to come out of that save as the bytes it was. Charts alone may differ, in what they keep of their cells:
/// programs that write wrong or no values there get the right ones, and are counted.
/// </summary>
public static class RoundtripCheck
{
    sealed class Result
    {
        public string Line = "";
        public long Cells;
        public int Charts;
        public bool Opened;
        public List<string> Notes = [];
    }

    public static int Run(List<string> names, bool verbose)
    {
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => results[name] = Check(name));
        var lines = new Dictionary<string, string>();
        var (opened, clean) = (0, 0);
        long cells = 0;
        var charts = 0;
        foreach (var name in names)
        {
            var result = results[name];
            lines[name] = result.Line;
            cells += result.Cells;
            charts += result.Charts;
            if (result.Opened)
            {
                opened++;
                if (result.Line.StartsWith("ok", StringComparison.Ordinal))
                    clean++;
            }
            if (verbose && result.Notes.Count > 0 || !result.Line.StartsWith("ok", StringComparison.Ordinal) && names.Count <= 60)
            {
                Console.WriteLine($"{name}: {result.Line}");
                foreach (var note in result.Notes.Take(verbose ? 12 : 4))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"roundtrip: {names.Count} workbooks, {opened} opened, {clean} of them the same after saving; {cells:N0} cells; {charts} charts got the values of their cells; {clock.Elapsed.TotalSeconds:F1} s");
        Baseline.Update("roundtrip", lines);
        return 0;
    }

    static Result Check(string name)
    {
        var result = new Result();
        // Read while another program may have it open (Excel asked by a check running at the same time).
        byte[] original;
        using (var file = new FileStream(Repo.File(name), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            original = new byte[file.Length];
            file.ReadExactly(original);
        }
        Workbook book;
        try
        {
            book = Workbook.Open(original, Repo.Password(name));
            foreach (var sheet in book.Sheets)
                sheet.Load();
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Line = "ok not opened";
            return result;
        }
        try
        {
            using (book)
            {
                result.Opened = true;
                var notes = result.Notes;
                var encrypted = original is [0xD0, 0xCF, ..];

                // Saved untouched: the same parts with the same bytes.
                var untouched = book.ToArray();
                if (!encrypted)
                    SameParts(original, untouched, notes);

                // Every sheet written from its cells: the same workbook when read again.
                book.TouchAll();
                var written = book.ToArray();
                result.Charts = OtherParts(original, Repo.Password(name), written, book, notes);
                using var again = Workbook.Open(written);
                if (again.Sheets.Count != book.Sheets.Count)
                    notes.Add($"sheets {book.Sheets.Count} -> {again.Sheets.Count}");
                for (var i = 0; i < Math.Min(book.Sheets.Count, again.Sheets.Count); i++)
                {
                    var (before, after) = (book.Sheets[i], again.Sheets[i]);
                    if (before.Name != after.Name || before.Kind != after.Kind || before.Visibility != after.Visibility)
                        notes.Add($"sheet {i}: {before.Name}/{before.Kind}/{before.Visibility} -> {after.Name}/{after.Kind}/{after.Visibility}");
                    after.Load();
                    result.Cells += SameSheet(before, after, notes);
                }

                // And written once more from what was read back: the same bytes.
                again.TouchAll();
                var twice = again.ToArray();
                using (var first = OpcPackage.Open(written))
                using (var second = OpcPackage.Open(twice))
                {
                    foreach (var part in first.PartNames.Order(StringComparer.Ordinal))
                    {
                        if (!second.Exists(part))
                            notes.Add($"second save lost {part}");
                        else if (!first.ReadBytes(part).AsSpan().SequenceEqual(second.ReadBytes(part)))
                            notes.Add($"second save wrote {part} otherwise ({Differ(first.ReadBytes(part), second.ReadBytes(part))})");
                    }
                }
                result.Line = notes.Count == 0 ? $"ok {result.Cells} cells" : $"diff {notes.Count} notes: {ReadCheck.Short(notes[0])}";
            }
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Line = $"fail {e.GetType().Name}: {ReadCheck.Short(e.Message)}";
            result.Notes.Add(e.ToString());
        }
        return result;
    }

    /// <summary>Where two parts first differ, with a little of both.</summary>
    static string Differ(byte[] a, byte[] b)
    {
        var at = 0;
        while (at < a.Length && at < b.Length && a[at] == b[at])
            at++;
        static string Around(byte[] bytes, int at) =>
            System.Text.Encoding.UTF8.GetString(bytes, Math.Max(0, at - 30), Math.Min(bytes.Length - Math.Max(0, at - 30), 90)).Replace('\n', ' ').Replace('\r', ' ');
        return $"at {at}: …{Around(a, at)}… / …{Around(b, at)}…";
    }

    /// <summary>
    /// After a save that wrote every sheet anew: the parts that are no sheets and not what cells point into (the shared
    /// texts, the metadata with its rich values) are the bytes they were. The number of charts that keep other values of their
    /// cells and are else as they were.
    /// </summary>
    static int OtherParts(byte[] original, string? password, byte[] saved, Workbook book, List<string> notes)
    {
        using var before = OpcPackage.Open(original, password);
        using var after = OpcPackage.Open(saved);
        static bool Is(OpcPackage package, string part, params ReadOnlySpan<string> kinds)
        {
            try
            {
                var type = package.ContentType(part);
                foreach (var kind in kinds)
                {
                    if (type.Contains(kind, StringComparison.Ordinal))
                        return true;
                }
                return false;
            }
            catch (Exception e) when (e is InvalidDataException or KeyNotFoundException or InvalidOperationException) { return false; }
        }
        static bool IsStrings(OpcPackage package, string part) => Is(package, part, "sharedStrings", "sheetMetadata", "rdrichvalue");
        // A workbook with that option is saved without the names in these and without its folder (the steps of "small privacy").
        bool NamesPeople(string part) =>
            book.RemovesPersonalInformation && Is(before, part, "core-properties", "extended-properties", "comments", "threadedcomments", "person", "pivotCacheDefinition", "main+xml");
        var sheets = book.Sheets.Where(s => s.Part != null && s.HasCells).Select(s => s.Part!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var names = before.PartNames.ToHashSet(StringComparer.OrdinalIgnoreCase);
        // A workbook that gets its first shared text gets the part for it, named by the content types and the workbook's relationships.
        var added = after.PartNames.Where(p => !names.Contains(p)).ToList();
        var gained = added.Count > 0 && added.All(p => IsStrings(after, p));
        var charts = 0;
        // Digital signatures go with the first change, named by the content types and the relationships of the package.
        static bool IsSignature(string part) => part.StartsWith("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase);
        var signed = names.Any(IsSignature);
        foreach (var part in names)
        {
            if (sheets.Contains(part) || IsStrings(before, part) || NamesPeople(part) || signed && (IsSignature(part) ? !after.Exists(part) : part is "/_rels/.rels" or OpcPackage.ContentTypesPart))
                continue;
            if (gained && (part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || part.EndsWith("[Content_Types].xml", StringComparison.Ordinal)))
                continue;
            if (!after.Exists(part))
                notes.Add($"written anew: {part} is gone");
            else if (!before.ReadBytes(part).AsSpan().SequenceEqual(after.ReadBytes(part)))
            {
                if (part.Contains("/charts/", StringComparison.OrdinalIgnoreCase) && Chart(before.ReadXml(part)) == Chart(after.ReadXml(part)))
                    charts++;
                else
                    notes.Add($"written anew: {part} changed");
            }
        }
        if (!gained)
        {
            foreach (var part in added)
                notes.Add($"written anew: {part} appeared");
        }
        return charts;
    }

    /// <summary>
    /// What a chart says without what it keeps of its cells: their values, whether these are numbers or words, what the axes
    /// take over from them, and the labels written out for programs that do not know those of cells.
    /// </summary>
    static string Chart(XDocument chart)
    {
        var root = new XElement(chart.Root!);
        foreach (var kept in root.Descendants().Where(e => e.Name.LocalName.EndsWith("Cache", StringComparison.Ordinal) || e.Name.LocalName is "baseTimeUnit" or "lblAlgn" or "noMultiLvlLbl" or "xForSave"
            || e.Name.LocalName == "numFmt" && (string?)e.Attribute("sourceLinked") is "1" or "true" || e.Name.LocalName == "bubbleSize" && e.Elements().All(l => l.Name.LocalName == "numLit")
            || e.Name.LocalName == "v" && e.Parent!.Name.LocalName == "txData").ToList())
        {
            if (kept.Name.LocalName != "xForSave")
                kept.Remove();
            else
                kept.Ancestors().FirstOrDefault(e => e.Name.LocalName == "dLbl")?.Remove();
        }
        foreach (var piece in root.Descendants().ToList())
        {
            if (piece.Name.LocalName is "numRef" or "strRef" or "multiLvlStrRef")
                piece.Name = "ref";
            else if (piece.Name.LocalName == "dateAx")
                piece.Name = piece.Name.Namespace + "catAx";
        }
        return root.ToString(SaveOptions.DisableFormatting);
    }

    static void SameParts(byte[] original, byte[] saved, List<string> notes)
    {
        using var before = OpcPackage.Open(original);
        using var after = OpcPackage.Open(saved);
        var names = before.PartNames.ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var part in names)
        {
            if (!after.Exists(part))
                notes.Add($"untouched save lost {part}");
            else if (!before.ReadBytes(part).AsSpan().SequenceEqual(after.ReadBytes(part)))
                notes.Add($"untouched save changed {part}");
        }
        foreach (var part in after.PartNames)
        {
            if (!names.Contains(part))
                notes.Add($"untouched save added {part}");
        }
    }

    /// <summary>
    /// Holds a sheet against what became of it; without its markup where that is compared elsewhere. In records every row
    /// has a height and every formula a value: a sheet read from them has these also where they were not said.
    /// </summary>
    internal static long SameSheet(Worksheet before, Worksheet after, List<string> notes, bool markup = true, bool records = false)
    {
        long cells = 0;
        var name = before.Name;
        void Note(string text)
        {
            if (notes.Count < 30)
                notes.Add($"{name}: {text}");
        }

        if (markup && before.RootStart != after.RootStart)
            Note($"root {ReadCheck.Short(before.RootStart)} -> {ReadCheck.Short(after.RootStart)}");
        var sections = before.Sections.Where(s => s.Name != "dimension").ToList();
        var sectionsAfter = after.Sections.Where(s => s.Name != "dimension").ToList();
        if (!markup)
            sections.Clear();
        else if (sections.Count != sectionsAfter.Count)
            Note($"sections {string.Join(",", sections.Select(s => s.Name))} -> {string.Join(",", sectionsAfter.Select(s => s.Name))}");
        else
        {
            for (var i = 0; i < sections.Count; i++)
            {
                if (sections[i].Name != sectionsAfter[i].Name || sections[i].Markup != sectionsAfter[i].Markup)
                    Note($"section {sections[i].Name} reads otherwise: {ReadCheck.Short(sections[i].Markup ?? "")} -> {ReadCheck.Short(sectionsAfter[i].Markup ?? "")}");
            }
        }

        var defaults = after.Sections.FirstOrDefault(s => s.Name == "sheetFormatPr")?.Markup ?? "";
        var standard = System.Text.RegularExpressions.Regex.Match(defaults, " defaultRowHeight=\"([^\"]*)\"") is { Success: true } height
            ? double.Parse(height.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) : double.NaN;
        var named = new HashSet<long>();
        static bool Named(in Cell cell) => cell.Kind == ValueKind.Error && (CellError)(byte)cell.Number is var error && error.Stored() != error.Text();
        var rows = Math.Max(before.Cells.RowCount, after.Cells.RowCount);
        for (var r = 0; r < rows; r++)
        {
            var (a, b) = (before.Cells.Row(r), after.Cells.Row(r));
            if (a == null && b == null)
                continue;
            if (a == null || b == null)
            {
                Note($"row {r + 1} {(a == null ? "appeared" : "is gone")}");
                continue;
            }
            // Heights are twentieths of a point in records, and one that is the sheet's own is not said, unless the sheet sets it for its rows; which rows were fitted, their heights say.
            var flags = markup ? ~RowFlags.None : ~RowFlags.Fitted;
            if (!Same(a.Height, b.Height) && !(!markup && double.IsNaN(a.Height) && b.Height == standard && defaults.Contains(" customHeight=", StringComparison.Ordinal)) && !(records && (double.IsNaN(a.Height) || Math.Abs(a.Height - (double.IsNaN(b.Height) ? standard : b.Height)) <= 0.026)) || !Same(a.Descent, b.Descent) || a.Style != b.Style && !(records && (a.Flags & RowFlags.CustomFormat) == 0) || (a.Flags & flags) != (b.Flags & flags) || a.OutlineLevel != b.OutlineLevel)
                Note($"row {r + 1}: height {a.Height}/{b.Height}, descent {a.Descent}/{b.Descent}, style {a.Style}/{b.Style}, flags {a.Flags}/{b.Flags}, level {a.OutlineLevel}/{b.OutlineLevel}");
            if (a.Count != b.Count)
            {
                Note($"row {r + 1}: {a.Count} cells -> {b.Count}");
                continue;
            }
            for (var i = 0; i < a.Count; i++)
            {
                cells++;
                ref readonly var x = ref a.Cells[i];
                ref readonly var y = ref b.Cells[i];
                var place = new CellRef(r, x.Column);
                if (x.Column != y.Column)
                {
                    Note($"row {r + 1}: column {x.Column} -> {y.Column}");
                    break;
                }
                // A formula without a result is marked as one calculated always in records, so that Excel works it out as it opens the file.
                var unknown = records && x.Kind == ValueKind.Empty && (x.Formula != null || (x.Flags & CellFlags.ArrayPart) != 0);
                if (unknown)
                {
                    if ((x.Formula == null) != (y.Formula == null))
                        Note($"{place}: the formula is gone");
                }
                else if (x.Kind != y.Kind || !x.Number.Equals(y.Number) && !(double.IsNaN(x.Number) && double.IsNaN(y.Number)))
                    Note($"{place}: {x.Value} -> {y.Value}");
                else if (x.Kind == ValueKind.Text && records && x.TextItem is RichText rich && y.TextItem is RichText read && rich.Text == read.Text)
                {
                    if (Binary.MarkupCompare.Difference(rich.Markup, read.Markup) is { } difference)
                        Note($"{place}: runs of a text: {difference}");
                }
                else if (x.Kind == ValueKind.Text && !SameText(x.TextItem, y.TextItem))
                    Note($"{place}: text {ReadCheck.Short(x.TextItem?.ToString() ?? "")} -> {ReadCheck.Short(y.TextItem?.ToString() ?? "")}");
                if (x.Rich != y.Rich)
                    Note($"{place}: rich value {x.Rich} -> {y.Rich}");
                if (x.Style != y.Style)
                    Note($"{place}: style {x.Style} -> {y.Style}");
                var kept = CellFlags.Formula | CellFlags.ArrayAnchor | CellFlags.ArrayPart | CellFlags.TableAnchor | CellFlags.Extra | CellFlags.Always;
                if (unknown)
                    kept &= ~CellFlags.Always;
                // One of the newer errors is written with metadata that names it: the cell read back has what the cell written had not.
                if (Named(in x) && (x.Flags & CellFlags.Extra) == 0)
                {
                    kept &= ~CellFlags.Extra;
                    named.Add(Grid.Key(r, x.Column));
                }
                if ((x.Flags & kept) != (y.Flags & kept))
                    Note($"{place}: flags {x.Flags & kept} -> {y.Flags & kept}");
                var (f, g) = (x.Formula, y.Formula);
                if (f != null && g != null)
                {
                    var (was, now) = (FormulaText.At(f, r, x.Column), FormulaText.At(g, r, y.Column));
                    if (was != now)
                        Note($"{place}: formula {ReadCheck.Short(was)} -> {ReadCheck.Short(now)}");
                }
            }
        }
        var extras = after.Extras.Where(e => !named.Contains(e.Key)).ToDictionary(e => e.Key, e => e.Value);
        SameTables(before.Extras.Copy(), extras, (a, b) => a.CellMetadata == b.CellMetadata && a.ValueMetadata == b.ValueMetadata && a.Phonetic == b.Phonetic
                                                          && a.AssignsName == b.AssignsName && a.Extensions == b.Extensions, "what few cells have", Note);
        SameTables(before.Arrays.Copy(), after.Arrays.Copy(), (a, b) => a.Range == b.Range && a.Always == b.Always && a.Dynamic == b.Dynamic, "array formulas", Note);
        SameTables(before.DataTables.Copy(), after.DataTables.Copy(), (a, b) => a.Range == b.Range && a.TwoDimensional == b.TwoDimensional && a.RowInput == b.RowInput
                                                                  && a.Deleted1 == b.Deleted1 && a.Deleted2 == b.Deleted2 && a.Input1 == b.Input1 && a.Input2 == b.Input2
                                                                  && a.Always == b.Always, "data tables", Note);
        return cells;
    }

    static void SameTables<T>(IReadOnlyDictionary<long, T> before, IReadOnlyDictionary<long, T> after, Func<T, T, bool> same, string what, Action<string> note)
    {
        if (before.Count != after.Count)
            note($"{what}: {before.Count} -> {after.Count}");
        foreach (var (key, value) in before)
        {
            if (!after.TryGetValue(key, out var other))
                note($"{what}: {Grid.Cell(key)} is gone");
            else if (!same(value, other))
                note($"{what}: {Grid.Cell(key)} reads otherwise");
        }
    }

    static bool Same(double a, double b) => a.Equals(b) || double.IsNaN(a) && double.IsNaN(b);

    static bool SameText(object? a, object? b) => (a, b) switch
    {
        (string x, string y) => x == y,
        (RichText x, RichText y) => x.Text == y.Text && x.Markup == y.Markup,
        _ => false,
    };
}
