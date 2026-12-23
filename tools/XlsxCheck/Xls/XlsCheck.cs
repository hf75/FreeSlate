using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Checks;

namespace XlsxCheck.Xls;

/// <summary>
/// The engine's reading of Excel 97-2003 workbooks against Excel's. Each .xls file Excel made (the chosen corpus
/// workbooks Excel saved as .xls, see xlstruth) and each of the projects' .xls files is opened by the engine and held
/// against the engine's reading of the .xlsx Excel saved from the same .xls: the sheets with their names, kinds and
/// states; every cell with its value, its formula as the file writes it and its format (number format, font, fill,
/// border, alignment, protection, named style); the rows; the columns, merged cells, hyperlinks, conditional formats,
/// validations, window and printing the sheet part says; the notes; the defined names. The projects' files Excel was
/// not asked to open (passwords, macros, damaged or hostile files) are still opened by the engine: each has to open or
/// end in an exception of the engine's kinds, in reasonable time.
/// </summary>
public static class XlsCheck
{
    sealed class Result
    {
        public string Line = "";
        public bool Opened, Held;
        public string? Failure;
        public long Cells, SameCells;
        public readonly Dictionary<string, int> Differences = [];
        public readonly List<string> Notes = [];

        public void Differ(string category, string note)
        {
            var count = Differences[category] = Differences.GetValueOrDefault(category) + 1;
            if (count <= 12 && Notes.Count < 200)
                Notes.Add($"[{category}] {note}");
        }
    }

    public static int Run(List<string> filters, bool verbose, bool wide = false) => Run("xls", Files(filters), verbose, wide);

    /// <summary>The files of this check whose names hold one of the words: their names, the .xls files, what Excel saved of them where it was asked.</summary>
    internal static List<(string Name, string Xls, string? Xlsx)> Files(List<string> filters)
    {
        var work = new List<(string Name, string Xls, string? Xlsx)>();
        bool Wanted(string name) => filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));
        foreach (var name in XlsChoice.Chosen())
        {
            var (xls, xlsx) = (XlsTruth.SavedOf(name), XlsTruth.ResavedOf(name));
            if (Wanted("corpus/" + name) && File.Exists(xls) && File.Exists(xlsx))
                work.Add(("corpus/" + name, xls, xlsx));
        }
        foreach (var name in XlsBooks.All())
        {
            var xlsx = XlsTruth.ConvertedOf(name);
            if (Wanted("projects/" + name))
                work.Add(("projects/" + name, XlsBooks.File(name), File.Exists(xlsx) ? xlsx : null));
        }
        return work;
    }

    /// <summary>Holds files against the .xlsx Excel saved of each (without one the engine only opens it) and remembers the outcome under the check's name.</summary>
    internal static int Run(string check, List<(string Name, string Xls, string? Xlsx)> work, bool verbose, bool wide)
    {
        noteWidth = wide ? 4000 : 160;
        var results = new ConcurrentDictionary<string, Result>();
        var running = new ConcurrentDictionary<string, Stopwatch>();
        var clock = Stopwatch.StartNew();
        using var watch = new Timer(_ =>
        {
            foreach (var (name, time) in running)
            {
                if (time.Elapsed.TotalSeconds > 30)
                    Console.WriteLine($"  still opening after {time.Elapsed.TotalSeconds:F0} s: {name}");
            }
        }, null, 30_000, 30_000);
        Parallel.ForEach(work, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, item =>
        {
            running[item.Name] = Stopwatch.StartNew();
            results[item.Name] = Check(item.Xls, item.Xlsx);
            running.TryRemove(item.Name, out _);
        });

        var lines = new Dictionary<string, string>();
        var (opened, held, alike) = (0, 0, 0);
        long cells = 0, same = 0;
        var categories = new SortedDictionary<string, (int Files, int Items)>(StringComparer.Ordinal);
        var failures = new Dictionary<string, int>();
        var foreign = new List<string>();
        foreach (var (name, _, xlsx) in work)
        {
            var result = results[name];
            lines[name] = result.Line;
            if (result.Opened)
                opened++;
            else if (result.Failure != null)
            {
                failures[result.Failure] = failures.GetValueOrDefault(result.Failure) + 1;
                if (!result.Failure.StartsWith("InvalidDataException", StringComparison.Ordinal) && !result.Failure.StartsWith("FormatException", StringComparison.Ordinal)
                    && !result.Failure.StartsWith("PasswordException", StringComparison.Ordinal))
                    foreign.Add($"{name}: {result.Failure}");
            }
            if (result.Held)
            {
                held++;
                cells += result.Cells;
                same += result.SameCells;
                if (result.Differences.Count == 0)
                    alike++;
                foreach (var (category, count) in result.Differences)
                {
                    var (files, items) = categories.GetValueOrDefault(category);
                    categories[category] = (files + 1, items + count);
                }
            }
            var shown = verbose ? 200 : work.Count <= 40 ? 8 : 0;
            if (shown > 0 && (result.Notes.Count > 0 || !result.Opened))
            {
                Console.WriteLine($"{name}: {result.Line}");
                foreach (var note in result.Notes.Take(shown))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"{check}: {work.Count} files, {opened} opened, {work.Count - opened} not; {held} held against Excel, {alike} alike in every respect; {cells:N0} cells, {same:N0} the same; {clock.Elapsed.TotalSeconds:F0} s");
        foreach (var (category, (files, items)) in categories)
            Console.WriteLine($"  {category}: {items:N0} differences in {files} files");
        foreach (var (failure, count) in failures.OrderByDescending(f => f.Value).Take(12))
            Console.WriteLine($"  not opened ({count}): {failure}");
        foreach (var line in foreign.Take(20))
            Console.WriteLine($"  NOT THE ENGINE'S KIND OF EXCEPTION: {line}");
        Baseline.Update(check, lines);
        return 0;
    }

    static Result Check(string xls, string? xlsx)
    {
        var result = new Result();
        Workbook mine;
        try
        {
            mine = Workbook.Open(xls);
            if (mine.Format is not (WorkbookFormat.Excel97 or WorkbookFormat.OlderExcel))
                throw new InvalidDataException($"The file was taken for {mine.Format}.");
            foreach (var sheet in mine.Sheets)
                sheet.Load();
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Failure = $"{e.GetType().Name}: {Cut(e.Message)}";
            result.Line = xlsx == null ? $"ok refused ({result.Failure})" : $"not opened: {result.Failure}";
            if (e is not (InvalidDataException or FormatException or PasswordException))
                result.Notes.Add(e.ToString());
            return result;
        }
        result.Opened = true;
        if (xlsx == null)
        {
            result.Line = "ok opened (Excel not asked)";
            mine.Dispose();
            return result;
        }
        using (mine)
        {
            Workbook excel;
            try
            {
                excel = Workbook.Open(File.ReadAllBytes(xlsx));
                foreach (var sheet in excel.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                result.Line = $"ok opened (Excel's file not read: {Cut(e.Message)})";
                return result;
            }
            using (excel)
            {
                result.Held = true;
                try
                {
                    Compare(mine, excel, result);
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    result.Differ("failures", $"{e.GetType().Name}: {Cut(e.Message)}");
                    result.Notes.Add(e.ToString());
                }
            }
        }
        result.Line = result.Differences.Count == 0
            ? $"ok {result.Cells} cells"
            : $"diff {string.Join(", ", result.Differences.OrderBy(d => d.Key, StringComparer.Ordinal).Select(d => $"{d.Key} {d.Value}"))}";
        return result;
    }

    /// <summary>Holds two workbooks against each other as this check does: how many cells, how many the same, the differences by category, and some of them in words.</summary>
    public static (long Cells, long Same, IReadOnlyDictionary<string, int> Differences, IReadOnlyList<string> Notes) Held(Workbook mine, Workbook other)
    {
        var result = new Result();
        Compare(mine, other, result);
        return (result.Cells, result.SameCells, result.Differences, result.Notes);
    }

    static void Compare(Workbook mine, Workbook excel, Result result)
    {
        if (mine.Sheets.Count != excel.Sheets.Count)
            result.Differ("sheets", $"{mine.Sheets.Count} sheets, Excel {excel.Sheets.Count}");
        for (var i = 0; i < Math.Min(mine.Sheets.Count, excel.Sheets.Count); i++)
        {
            var (a, b) = (mine.Sheets[i], excel.Sheets[i]);
            if (a.Name != b.Name || a.Kind != b.Kind || a.Visibility != b.Visibility)
                result.Differ("sheets", $"sheet {i + 1}: {a.Name}/{a.Kind}/{a.Visibility}, Excel {b.Name}/{b.Kind}/{b.Visibility}");
            SameSheet(mine, a, excel, b, result);
        }
        var names = Names(mine);
        var excelNames = Names(excel);
        foreach (var name in names.Except(excelNames))
            result.Differ("names", $"{name}, Excel has not");
        foreach (var name in excelNames.Except(names))
            result.Differ("names", $"Excel has {name}");
    }

    static List<string> Names(Workbook book) =>
        [.. book.Names.Select(n => $"{n.Sheet?.Name}!{n.Name}={n.Text}{(n.Hidden ? " hidden" : "")}").Order(StringComparer.Ordinal)];

    static void SameSheet(Workbook mine, Worksheet a, Workbook excel, Worksheet b, Result result)
    {
        var name = a.Name;
        var styles = new Dictionary<int, Style>();
        var excelStyles = new Dictionary<int, Style>();
        Style StyleOf(Workbook book, Dictionary<int, Style> cache, int index)
        {
            if (!cache.TryGetValue(index, out var style))
                cache[index] = style = Describe(book.Styles, book.Styles.CellFormat(index));
            return style;
        }

        // How a place without a cell looks: as its row, or as its column.
        Style Under(Workbook book, Dictionary<int, Style> cache, Worksheet sheet, Row row, int column) =>
            StyleOf(book, cache, (row.Flags & RowFlags.CustomFormat) != 0 ? row.Style : sheet.ColumnStyle(column));

        var rows = Math.Max(a.Cells.RowCount, b.Cells.RowCount);
        var nothing = new OwnRow();
        for (var r = 0; r < rows; r++)
        {
            var (x, y) = (a.Cells.Row(r), b.Cells.Row(r));
            if (x is { IsBlank: true })
                x = null;
            if (y is { IsBlank: true })
                y = null;
            if (x == null && y == null)
                continue;
            var place = $"{name}!{r + 1}";
            // One that only one of the two tells of says nothing where the height is the one the other gives it.
            const RowFlags kept = RowFlags.Hidden | RowFlags.CustomHeight | RowFlags.Collapsed | RowFlags.ThickTop | RowFlags.ThickBottom;
            if (x == null || y == null)
            {
                if ((x ?? y)! is var only && (only.OutlineLevel != 0 || (only.Flags & kept & ~RowFlags.CustomHeight) != 0 || a.RowHeight(r) != b.RowHeight(r)))
                    result.Differ("rows", $"row {place} {(x == null ? "only in Excel's" : "not in Excel's")}");
                (x, y) = (x ?? nothing, y ?? nothing);
            }
            else if (!SameHeight(a, b, r, x.Height, y.Height) || (x.Flags & kept) != (y.Flags & kept) || x.OutlineLevel != y.OutlineLevel)
                result.Differ("rows", $"row {place}: height {x.Height}/{y.Height}, flags {x.Flags & kept}/{y.Flags & kept}, level {x.OutlineLevel}/{y.OutlineLevel}");
            // Its format counts where the places without a cell look otherwise.
            if (((x.Flags | y.Flags) & RowFlags.CustomFormat) != 0)
            {
                for (int column = 0, p = 0, q = 0; column < 256; column++)
                {
                    var here = p < x.Count && x.Cells[p].Column == column;
                    var there = q < y.Count && y.Cells[q].Column == column;
                    (p, q) = (here ? p + 1 : p, there ? q + 1 : q);
                    if (!here && !there && Under(mine, styles, a, x, column).All != Under(excel, excelStyles, b, y, column).All)
                    {
                        result.Differ("rows", $"row {place}: looks otherwise from column {column + 1}");
                        break;
                    }
                }
            }
            int i = 0, j = 0;
            while (i < x.Count || j < y.Count)
            {
                // A blank cell the other has not is none where that looks the same there.
                if (j >= y.Count || i < x.Count && x.Cells[i].Column < y.Cells[j].Column)
                {
                    if (x.Cells[i] is not { Kind: ValueKind.Empty, Formula: null } || StyleOf(mine, styles, x.Cells[i].Style).All != Under(excel, excelStyles, b, y, x.Cells[i].Column).All)
                        result.Differ("values", $"{new CellRef(r, x.Cells[i].Column)} {x.Cells[i].Value} not in Excel's");
                    i++;
                    continue;
                }
                if (i >= x.Count || x.Cells[i].Column > y.Cells[j].Column)
                {
                    if (y.Cells[j] is not { Kind: ValueKind.Empty, Formula: null } || StyleOf(excel, excelStyles, y.Cells[j].Style).All != Under(mine, styles, a, x, y.Cells[j].Column).All)
                        result.Differ("values", $"{new CellRef(r, y.Cells[j].Column)} only in Excel's: {y.Cells[j].Value}");
                    j++;
                    continue;
                }
                ref readonly var p = ref x.Cells[i];
                ref readonly var q = ref y.Cells[j];
                var cell = $"{name}!{new CellRef(r, p.Column)}";
                result.Cells++;
                var alike = true;
                if (p.Kind != q.Kind || !p.Number.Equals(q.Number) && !(double.IsNaN(p.Number) && double.IsNaN(q.Number))
                    || p.Kind == ValueKind.Text && p.TextItem?.ToString() != q.TextItem?.ToString())
                {
                    result.Differ("values", $"{cell}: {Short(p)}, Excel {Short(q)}");
                    alike = false;
                }
                var (f, g) = (p.Formula, q.Formula);
                var formulaFlags = CellFlags.Formula | CellFlags.ArrayAnchor | CellFlags.ArrayPart | CellFlags.TableAnchor;
                if ((p.Flags & formulaFlags) != (q.Flags & formulaFlags))
                {
                    result.Differ("formulas", $"{cell}: flags {p.Flags & formulaFlags}, Excel {q.Flags & formulaFlags}");
                    alike = false;
                }
                else if (f != null && g != null)
                {
                    var (mineText, excelText) = (FormulaText.At(f, r, p.Column), FormulaText.At(g, r, q.Column));
                    if (mineText != excelText)
                    {
                        result.Differ("formulas", $"{cell}: {Cut(mineText)}, Excel {Cut(excelText)}");
                        alike = false;
                    }
                }
                var (s, t) = (StyleOf(mine, styles, p.Style), StyleOf(excel, excelStyles, q.Style));
                if (s.All != t.All)
                {
                    alike = false;
                    foreach (var (category, mineText, excelText) in s.Parts.Zip(t.Parts, (u, v) => (u.Category, u.Text, v.Text)))
                    {
                        if (mineText != excelText)
                            result.Differ(category, $"{cell}: {mineText}, Excel {excelText}");
                    }
                }
                if (alike)
                    result.SameCells++;
                i++;
                j++;
            }
        }

        var arrays = a.Arrays.Values.Select(v => $"{v.Range} {v.Always}").Order(StringComparer.Ordinal).ToList();
        var excelArrays = b.Arrays.Values.Select(v => $"{v.Range} {v.Always}").Order(StringComparer.Ordinal).ToList();
        if (!arrays.SequenceEqual(excelArrays))
            result.Differ("formulas", $"{name}: array formulas {Cut(string.Join(" ", arrays))}, Excel {Cut(string.Join(" ", excelArrays))}");
        var tables = a.DataTables.Values.Select(v => $"{v.Range} {v.TwoDimensional} {v.RowInput} {v.Input1} {v.Input2}").Order(StringComparer.Ordinal).ToList();
        var excelTables = b.DataTables.Values.Select(v => $"{v.Range} {v.TwoDimensional} {v.RowInput} {v.Input1} {v.Input2}").Order(StringComparer.Ordinal).ToList();
        if (!tables.SequenceEqual(excelTables))
            result.Differ("formulas", $"{name}: data tables {Cut(string.Join(" ", tables))}, Excel {Cut(string.Join(" ", excelTables))}");

        // The sheet's other elements, written in a form that leaves out what only names a place in the package.
        var sections = Sections(mine, a, styles, b);
        var excelSections = Sections(excel, b, excelStyles, null);
        foreach (var key in sections.Keys.Union(excelSections.Keys).Order(StringComparer.Ordinal))
        {
            var category = Category(key);
            var mineList = sections.GetValueOrDefault(key) ?? [];
            var excelList = excelSections.GetValueOrDefault(key) ?? [];
            foreach (var item in mineList.Except(excelList))
                result.Differ(category, $"{name}: {Cut(item)}, Excel has not");
            foreach (var item in excelList.Except(mineList))
                result.Differ(category, $"{name}: Excel has {Cut(item)}");
        }

        var notes = Notes(mine, a);
        var excelNotes = Notes(excel, b);
        foreach (var note in notes.Except(excelNotes))
            result.Differ("notes", $"{name}: {Cut(note)}, Excel has not");
        foreach (var note in excelNotes.Except(notes))
            result.Differ("notes", $"{name}: Excel has {Cut(note)}");
    }

    static string Short(Cell cell) => cell.Kind == ValueKind.Text ? $"\"{Cut(cell.TextItem?.ToString() ?? "")}\"" : $"{cell.Kind} {cell.Value}";

    /// <summary>How long a note may be: longer with --wide.</summary>
    static int noteWidth = 160;

    static string Cut(string text, int max = 0)
    {
        max = max > 0 ? max : noteWidth;
        text = text.Replace("\r", "\\r").Replace("\n", "\\n");
        return text.Length > max ? text[..max] + "…" : text;
    }

    /// <summary>Whether a row is as high in both, one without a height as high as its contents make it.</summary>
    static bool SameHeight(Worksheet a, Worksheet b, int row, double mine, double excel) => double.IsNaN(mine) == double.IsNaN(excel)
        ? double.IsNaN(mine) || Math.Abs(mine - excel) < 1e-9 : a.IsRowHidden(row) || b.IsRowHidden(row) || Math.Abs(a.RowHeight(row) - b.RowHeight(row)) < 1e-9;

    static string Category(string section) => section switch
    {
        "mergeCells" => "merged",
        "cols" => "columns",
        "hyperlinks" => "hyperlinks",
        "conditionalFormatting" => "conditional formats",
        "dataValidations" => "validations",
        "sheetViews" or "sheetPr" or "sheetFormatPr" => "views",
        "printOptions" or "pageMargins" or "pageSetup" or "headerFooter" or "rowBreaks" or "colBreaks" => "printing",
        "sheetProtection" or "protectedRanges" => "sheet protection",
        "autoFilter" or "sortState" => "filters",
        "legacyDrawing" or "drawing" or "legacyDrawingHF" or "picture" or "oleObjects" or "controls" => "objects",
        _ => "other parts (" + section + ")",
    };

    // ------------------------------------------------------------------------------------------------------------
    // Formats

    sealed record Style(string All, (string Category, string Text)[] Parts);

    /// <summary>What the German Excel that saved the files knows as built-in formats under another code: its own form of each, and the American one with its currency.</summary>
    static readonly Dictionary<string, string> OwnFormats = Culture.DeDE.Words.BuiltIn.Keys.Order()
        .Select(id => (Own: NumberFormat.FiledBuiltIn(id, Culture.DeDE), Filed: American(id))).Where(f => f.Own != null && f.Filed != null)
        .GroupBy(f => f.Own!).ToDictionary(g => g.Key, g => g.First().Filed!);

    static string? American(int id) => NumberFormat.FiledBuiltIn(id, Culture.EnUS)?.Replace("\"$\"", "\"€\"", StringComparison.Ordinal);

    /// <summary>
    /// The code of a cell's number format, one that is a format of Excel's own as an American file has it with the
    /// currency of the Excel that saved it: that writes the formats for money as "€"#,##0.00_), whatever it shows.
    /// </summary>
    internal static string FormatCode(CellFormat format)
    {
        var (id, code) = (format.NumberFormatId, format.NumberFormatCode);
        if (id is >= 5 and <= 8 or >= 37 and <= 44 && Culture.EnUS.Words.BuiltIn.TryGetValue(id, out var usual) && usual == code)
            return American(id) ?? code;
        return OwnFormats.GetValueOrDefault(code, code);
    }

    static Style Describe(Stylesheet styles, CellFormat format)
    {
        string Color(StyleColor? color) => color is not { } c ? "-" : styles.Resolve(c) is { } rgb ? rgb.ToString("X8", CultureInfo.InvariantCulture) : $"{c.Kind}{c.Value}";
        var font = format.Font;
        var fontText = $"{font.Name} {font.Size.ToString(CultureInfo.InvariantCulture)}{(font.Bold ? " b" : "")}{(font.Italic ? " i" : "")}{(font.Strike ? " s" : "")}"
                       + $"{(font.Outline ? " o" : "")}{(font.Shadow ? " sh" : "")}{(font.Condense ? " c" : "")}{(font.Extend ? " e" : "")} u{font.Underline} v{font.VerticalAlign}"
                       + $" {font.Scheme} color {Color(font.Color)} family {font.Family} charset {font.Charset}";
        var fill = format.Fill;
        var fillText = fill.Gradient is { } gradient
            ? $"gradient {gradient.Path} {gradient.Degree} {string.Join(",", gradient.Stops.Select(s => $"{s.Position}:{Color(s.Color)}"))}"
            : fill.Pattern == FillPattern.None ? "none" : $"{fill.Pattern} {Color(fill.Foreground)} {Color(fill.Background)}";
        var border = format.Border;
        string Edge(BorderEdge edge) => edge.Style == BorderStyle.None ? "-" : $"{edge.Style} {Color(edge.Color)}";
        var borderText = $"l {Edge(border.Left)}; r {Edge(border.Right)}; t {Edge(border.Top)}; b {Edge(border.Bottom)}; d {Edge(border.Diagonal)} {(border.DiagonalUp ? "up" : "")}{(border.DiagonalDown ? "down" : "")}";
        var alignment = format.Alignment;
        var alignmentText = $"{alignment.Horizontal} {alignment.Vertical}{(alignment.WrapText ? " wrap" : "")}{(alignment.ShrinkToFit ? " shrink" : "")} indent {alignment.Indent} rotation {alignment.TextRotation} order {alignment.ReadingOrder}{(alignment.JustifyLastLine ? " last" : "")}";
        var protectionText = $"{(format.Protection.Locked ? "locked" : "unlocked")}{(format.Protection.Hidden ? " hidden" : "")}";
        // A built-in style by its number: its name is in the language of the Excel that wrote the file.
        var named = format.NamedStyle is { } style ? style.BuiltinId >= 0 ? $"builtin {style.BuiltinId}" : style.Name : "-";
        (string, string)[] parts =
        [
            ("number formats", FormatCode(format) + (format.QuotePrefix ? " quoted" : "")),
            ("fonts", fontText),
            ("fills", fillText),
            ("borders", borderText),
            ("alignment", alignmentText),
            ("protection", protectionText),
            ("named styles", named),
        ];
        return new Style(string.Join(" | ", parts.Select(p => p.Item2)), parts);
    }

    static string DescribeDxf(Stylesheet styles, int index)
    {
        if (index < 0 || index >= styles.DifferentialFormats.Count)
            return "none";
        var dxf = styles.DifferentialFormats[index];
        string Color(StyleColor? color) => color is not { } c ? "-" : styles.Resolve(c) is { } rgb ? rgb.ToString("X8", CultureInfo.InvariantCulture) : $"{c.Kind}{c.Value}";
        var text = new StringBuilder();
        if (dxf.NumberFormatCode != null)
            text.Append("numFmt ").Append(dxf.NumberFormatCode).Append("; ");
        if (dxf.Bold != null)
            text.Append("b ").Append(dxf.Bold).Append("; ");
        if (dxf.Italic != null)
            text.Append("i ").Append(dxf.Italic).Append("; ");
        if (dxf.Strike != null)
            text.Append("s ").Append(dxf.Strike).Append("; ");
        if (dxf.Underline != null)
            text.Append("u ").Append(dxf.Underline).Append("; ");
        if (dxf.FontColor != null)
            text.Append("color ").Append(Color(dxf.FontColor)).Append("; ");
        if (dxf.Fill is { } fill)
            text.Append("fill ").Append(fill.Pattern).Append(' ').Append(Color(fill.Foreground)).Append(' ').Append(Color(fill.Background)).Append("; ");
        if (dxf.Border is { } border)
            text.Append("border ").Append(border.Left.Style).Append(Color(border.Left.Color)).Append(' ').Append(border.Right.Style).Append(Color(border.Right.Color))
                .Append(' ').Append(border.Top.Style).Append(Color(border.Top.Color)).Append(' ').Append(border.Bottom.Style).Append(Color(border.Bottom.Color)).Append("; ");
        if (dxf.Alignment is { } alignment)
            text.Append("alignment ").Append(alignment.Horizontal).Append(' ').Append(alignment.Vertical).Append("; ");
        if (dxf.Protection is { } protection)
            text.Append("protection ").Append(protection.Locked).Append(' ').Append(protection.Hidden).Append("; ");
        return text.ToString();
    }

    // ------------------------------------------------------------------------------------------------------------
    // Sections and notes

    const string Namespaces = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                              + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                              + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                              + "xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" "
                              + "xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" "
                              + "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
                              + "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"";

    /// <param name="excel">Excel's sheet where this is the engine's.</param>
    static Dictionary<string, List<string>> Sections(Workbook book, Worksheet sheet, Dictionary<int, Style> styles, Worksheet? excel)
    {
        var sections = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        foreach (var section in sheet.Sections)
        {
            if (section.Markup == null || section.Name is "dimension" or "")
                continue;
            if (!sections.TryGetValue(section.Name, out var list))
                sections[section.Name] = list = [];
            // Whether a sheet is still to be calculated is a matter of what Excel did with it before it saved.
            if (section.Name is "cols" or "sheetCalcPr")
                continue;
            // The order of merged cells is Excel's own business: it keeps them in lists of some and writes the last one first.
            if (section.Name == "mergeCells")
                list.AddRange(Regex.Matches(section.Markup, "ref=\"([^\"]*)\"").Select(m => m.Groups[1].Value));
            else
                list.Add(Canonical(book, sheet, section.Markup));
        }
        if (sheet.Kind != SheetKind.Chart)
        {
            sections["cols"] = [.. Columns(book, sheet, styles, excel)];
            // What a sheet that says nothing of its rows has.
            if (!sections.ContainsKey("sheetFormatPr"))
                sections["sheetFormatPr"] = [$"<sheetFormatPr defaultRowHeight=\"{Number(sheet.RowHeight(65000).ToString(CultureInfo.InvariantCulture))}\"></sheetFormatPr>"];
        }
        return sections;
    }

    /// <summary>
    /// The columns the format has, each on its own: how wide it is, whatever says so (the Excel of another country gives
    /// each of them a width where the file's standard width is not its own), and what else the sheet says of it. A
    /// column nobody set that is as wide as Excel's own standard, ten digits in the German one here, it takes for one that
    /// says nothing and makes it as wide as the sheet's base width says (measured: 10.71 characters in a sheet of base
    /// width 8 are 8.43); the engine keeps what the file says, as the Excel of another country does. A sheet without a
    /// base width has ten digits here, eight elsewhere.
    /// </summary>
    static IEnumerable<string> Columns(Workbook book, Worksheet sheet, Dictionary<int, Style> styles, Worksheet? excel)
    {
        var said = new string?[256];
        var format = sheet.Sections.FirstOrDefault(s => s.Name == "sheetFormatPr")?.Markup;
        var digits = format != null && Regex.Match(format, "baseColWidth=\"(\\d+)\"") is { Success: true } given ? int.Parse(given.Groups[1].Value, CultureInfo.InvariantCulture) : 8;
        var font = book.Styles.DefaultFont;
        var digit = book.TextMeasurer.Font(font.Name, font.Size, font.Bold, font.Italic).DigitWidth;
        var (own, basic) = (Worksheet.BasePixels(10, digit), Worksheet.BasePixels(digits, digit));
        foreach (var section in sheet.Sections.Where(s => s.Name == "cols" && s.Markup != null))
        {
            XElement root;
            try
            {
                root = XElement.Parse($"<root {Namespaces}>{section.Markup}</root>");
            }
            catch (XmlException)
            {
                yield break;
            }
            foreach (var col in root.Descendants().Where(e => e.Name.LocalName == "col"))
            {
                var min = (int?)col.Attribute("min") ?? 1;
                var max = (int?)col.Attribute("max") ?? min;
                var style = (int?)col.Attribute("style") ?? 0;
                if (!styles.TryGetValue(style, out var described))
                    styles[style] = described = Describe(book.Styles, book.Styles.CellFormat(style));
                var rest = string.Concat(col.Attributes().Where(a => a.Name.LocalName is not ("min" or "max" or "style" or "width" or "customWidth")).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal)
                    .Select(a => $" {a.Name.LocalName}={Number(a.Value)}"));
                for (var c = Math.Max(min, 1); c <= Math.Min(max, 256); c++)
                    said[c - 1] = style == 0 ? rest : $"{rest} style {described.All}";
            }
        }
        for (var c = 0; c < said.Length; c++)
        {
            var pixels = sheet.ColumnPixels(c);
            if (excel?.ColumnPixels(c) is { } other && (pixels == own && other == basic || format == null && pixels == basic && other == own))
                pixels = other;
            yield return $"column {c + 1}: {pixels}{said[c]}";
        }
    }

    /// <summary>An id of the kind Excel makes at random ("{…}") as the same text for all, so that only where they stand counts.</summary>
    static string Guid(string value) =>
        value.Length == 38 && value[0] == '{' && value[^1] == '}' && System.Guid.TryParse(value, out _) ? "{id}" : value;

    static string Number(string value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number.ToString("R", CultureInfo.InvariantCulture) : value;

    static string Canonical(Workbook book, Worksheet sheet, string markup)
    {
        XElement root;
        try
        {
            root = XElement.Parse($"<root {Namespaces}>{markup}</root>");
        }
        catch (XmlException)
        {
            return markup;
        }
        var text = new StringBuilder();
        void Write(XElement element)
        {
            text.Append('<').Append(element.Name.LocalName);
            foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal))
            {
                var (name, value) = (attribute.Name.LocalName, attribute.Value);
                if (name is "uid" or "dyDescent" || attribute.Name.NamespaceName.Contains("relationships", StringComparison.Ordinal) && name == "id" && element.Name.LocalName is "legacyDrawing" or "drawing")
                    continue;
                // The columns say how wide they are.
                if (element.Name.LocalName == "sheetFormatPr" && name is "baseColWidth" or "defaultColWidth")
                    continue;
                if (attribute.Name.NamespaceName.Contains("relationships", StringComparison.Ordinal) && name == "id" && sheet.Part != null)
                {
                    // Excel counts the settings of printers in custom views as well: that there are some is what counts.
                    value = book.Package.Relationship(sheet.Part, value)?.Target ?? value;
                    if (value.Contains("/printerSettings/", StringComparison.Ordinal))
                        value = "printerSettings";
                }
                // What a file says nothing of has the margins of the country Excel runs in: 2 and 2.5 cm here, 0.75 and
                // 1 inch elsewhere, which the engine takes.
                else if (element.Name.LocalName == "pageMargins")
                    value = (Number(value), name) switch
                    {
                        ("0.787401575", "left" or "right") => "0.75",
                        ("0.984251969", "top" or "bottom") => "1",
                        (var margin, _) => margin,
                    };
                else if (name == "dxfId" && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var dxf))
                    value = DescribeDxf(book.Styles, dxf);
                else if (name == "fontId" && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) && (uint)number < (uint)book.Styles.Fonts.Count)
                    value = book.Styles.Fonts[number] is var font ? $"{font.Name} {font.Size}" : value;
                else
                    value = Number(Guid(value));
                text.Append(' ').Append(name).Append("=\"").Append(value).Append('"');
            }
            text.Append('>');
            if (!element.HasElements)
                text.Append(Guid(element.Value));
            foreach (var child in element.Elements())
                Write(child);
            text.Append("</").Append(element.Name.LocalName).Append('>');
        }
        foreach (var element in root.Elements())
            Write(element);
        return text.ToString();
    }

    /// <summary>The sheet's notes: cell, author and text of each.</summary>
    static List<string> Notes(Workbook book, Worksheet sheet)
    {
        if (sheet.Part == null)
            return [];
        var notes = new List<string>();
        foreach (var relationship in book.Package.Relationships(sheet.Part).Where(r => r.Type.EndsWith("/comments", StringComparison.Ordinal) && !r.External))
        {
            if (!book.Package.Exists(relationship.Target))
                continue;
            var xml = book.Package.ReadXml(relationship.Target).Root!;
            XNamespace main = xml.Name.Namespace;
            var authors = xml.Element(main + "authors")?.Elements(main + "author").Select(a => a.Value).ToList() ?? [];
            foreach (var comment in xml.Element(main + "commentList")?.Elements(main + "comment") ?? [])
            {
                var author = (int?)comment.Attribute("authorId") is { } id && id >= 0 && id < authors.Count ? authors[id] : "";
                var text = string.Concat(comment.Descendants(main + "t").Select(t => t.Value));
                notes.Add($"{(string?)comment.Attribute("ref")} by {author}: {text}");
            }
        }
        notes.Sort(StringComparer.Ordinal);
        return notes;
    }
}
