using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Checks;

namespace XlsxCheck.Xls;

/// <summary>
/// The sheets Excel handed out in the formats of Excel 2, 3 and 4 (see <see cref="OlderTruth"/>) as the engine opens them,
/// held against the .xlsx Excel saved of the same workbook's file for Excel 5.0 and 95: Excel here opens none of the three
/// itself. What a version cannot hold is left out of the comparison: text beyond 255 characters or the code page, colors
/// beyond the first of the palette, the alignments, lines and fills the version does not know.
/// </summary>
static class OlderSheets
{
    sealed class Result
    {
        public string Line = "";
        public bool Opened;
        public long Cells, Same;
        public readonly Dictionary<string, int> Differences = [];
        public readonly List<string> Notes = [];

        public void Differ(string category, string note)
        {
            var count = Differences[category] = Differences.GetValueOrDefault(category) + 1;
            if (count <= 12 && Notes.Count < 200)
                Notes.Add($"[{category}] {note}");
        }
    }

    public static int Run(List<string> filters, bool verbose)
    {
        var versions = filters.Where(f => f is "2" or "3" or "4").Select(int.Parse).ToList();
        var names = filters.Where(f => f is not ("2" or "3" or "4")).ToList();
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        var work = XlsChoice.Chosen().Where(n => names.Count == 0 || names.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).ToList();
        Parallel.ForEach(work, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => Book(name, versions, results));

        foreach (var version in new[] { 4, 3, 2 }.Where(v => versions.Count == 0 || versions.Contains(v)))
        {
            var ending = $".biff{version}";
            var mine = results.Where(r => r.Key.EndsWith(ending, StringComparison.Ordinal)).OrderBy(r => r.Key, StringComparer.Ordinal).ToList();
            foreach (var (name, result) in mine)
            {
                if ((verbose || work.Count <= 10) && (result.Notes.Count > 0 || !result.Opened))
                {
                    Console.WriteLine($"{name}: {result.Line}");
                    foreach (var note in result.Notes)
                        Console.WriteLine($"    {note}");
                }
            }
            Console.WriteLine($"older sheets, Excel {version}: {mine.Count} sheets, {mine.Count(r => r.Value.Opened)} opened, {mine.Count(r => r.Value.Opened && r.Value.Differences.Count == 0)} alike in all the version holds; "
                              + $"{mine.Sum(r => r.Value.Cells):N0} cells, {mine.Sum(r => r.Value.Same):N0} the same");
            foreach (var category in mine.SelectMany(r => r.Value.Differences).GroupBy(d => d.Key).OrderBy(g => g.Key, StringComparer.Ordinal))
                Console.WriteLine($"  {category.Key}: {category.Sum(d => d.Value):N0} differences in {category.Count()} sheets");
            foreach (var failure in mine.Where(r => !r.Value.Opened).GroupBy(r => r.Value.Line).OrderByDescending(g => g.Count()).Take(8))
                Console.WriteLine($"  {failure.Key} ({failure.Count()})");
        }
        Console.WriteLine($"{clock.Elapsed.TotalSeconds:F0} s");
        Baseline.Update("older-sheets", results.ToDictionary(r => r.Key, r => r.Value.Line));
        return 0;
    }

    static void Book(string name, List<int> versions, ConcurrentDictionary<string, Result> results)
    {
        if (!File.Exists(OlderTruth.ResavedOf(name)))
            return;
        Workbook? excel = null;
        try
        {
            for (var sheet = 1; sheet < 300; sheet++)
            {
                for (var version = 2; version <= 4; version++)
                {
                    var file = OlderTruth.SheetOf(name, sheet, version);
                    if (versions.Count > 0 && !versions.Contains(version) || !File.Exists(file))
                        continue;
                    var result = results[$"{name}.{sheet}.biff{version}"] = new Result();
                    try
                    {
                        excel ??= Loaded(File.ReadAllBytes(OlderTruth.ResavedOf(name)));
                        using var mine = Loaded(File.ReadAllBytes(file));
                        result.Opened = true;
                        if (sheet <= excel.Sheets.Count)
                            new Comparison(mine, excel, version, result).Sheet(mine.Sheets[0], excel.Sheets[sheet - 1]);
                        result.Line = result.Differences.Count == 0
                            ? $"ok {result.Cells} cells"
                            : $"diff {string.Join(", ", result.Differences.OrderBy(d => d.Key, StringComparer.Ordinal).Select(d => $"{d.Key} {d.Value}"))}";
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        result.Line = $"not opened: {e.GetType().Name}: {e.Message}";
                        if (e is not (InvalidDataException or FormatException))
                            result.Notes.Add(e.ToString());
                    }
                }
            }
        }
        finally
        {
            excel?.Dispose();
        }
    }

    static Workbook Loaded(byte[] bytes)
    {
        var book = Workbook.Open(bytes);
        foreach (var sheet in book.Sheets)
            sheet.Load();
        return book;
    }

    /// <summary>One sheet against Excel's, by what the version holds.</summary>
    sealed class Comparison(Workbook mine, Workbook excel, int version, Result result)
    {
        static readonly Encoding Western = CodePagesEncodingProvider.Instance.GetEncoding(1252)!;

        readonly Dictionary<(bool, int), string[]> looks = [];

        public void Sheet(Worksheet a, Worksheet b)
        {
            for (var r = 0; r < Math.Min(Math.Max(a.Cells.RowCount, b.Cells.RowCount), 16384); r++)
                Line(r, a.Cells.Row(r), b.Cells.Row(r), a, b);
            for (var column = 0; column < 256; column++)
            {
                var (x, y) = (a.IsColumnHidden(column) ? 0 : a.ColumnWidth(column), b.IsColumnHidden(column) ? 0 : b.ColumnWidth(column));
                if (Math.Abs(x - y) > 0.001)
                    result.Differ("columns", $"column {column + 1}: {x}, Excel {y}");
            }
            var (names, excelNames) = (Names(mine, null), Names(excel, b));
            foreach (var name in names.Except(excelNames))
                result.Differ("names", $"{name}, Excel has not");
            foreach (var name in excelNames.Except(names))
                result.Differ("names", $"Excel has {name}");
        }

        /// <summary>The names a sheet sees that speak of it alone: the only ones that a file of one sheet can have.</summary>
        static List<string> Names(Workbook book, Worksheet? sheet) =>
            [.. book.Names.Where(n => sheet == null || n.Sheet == null || n.Sheet == sheet).Select(n => $"{n.Name}={n.Text}").Order(StringComparer.Ordinal)];

        void Line(int r, Row? x, Row? y, Worksheet a, Worksheet b)
        {
            var (i, j) = (0, 0);
            var (left, right) = (x?.Count ?? 0, y?.Count ?? 0);
            while (i < left || j < right)
            {
                if (j >= right || i < left && x!.Cells[i].Column < y!.Cells[j].Column)
                {
                    result.Differ("values", $"{new CellRef(r, x!.Cells[i].Column)} {x.Cells[i].Value} not in Excel's");
                    i++;
                    continue;
                }
                if (y!.Cells[j].Column > 255)
                    break;
                if (i >= left || x!.Cells[i].Column > y.Cells[j].Column)
                {
                    result.Differ("values", $"{new CellRef(r, y.Cells[j].Column)} only in Excel's: {y.Cells[j].Value}");
                    j++;
                    continue;
                }
                ref readonly var p = ref x.Cells[i];
                ref readonly var q = ref y.Cells[j];
                var cell = new CellRef(r, p.Column).ToString();
                result.Cells++;
                var alike = true;
                if (!SameValue(p, q))
                {
                    result.Differ("values", $"{cell}: {Short(p)}, Excel {Short(q)}");
                    alike = false;
                }
                var (f, g) = (p.Formula, q.Formula);
                if ((f == null) != (g == null))
                {
                    result.Differ("formulas", $"{cell}: {(f == null ? "none" : FormulaText.At(f, r, p.Column))}, Excel {(g == null ? "none" : FormulaText.At(g, r, q.Column))}");
                    alike = false;
                }
                else if (f != null && g != null && FormulaText.At(f, r, p.Column) is var mineText && FormulaText.At(g, r, q.Column) is var excelText && mineText != excelText)
                {
                    result.Differ("formulas", $"{cell}: {mineText}, Excel {excelText}");
                    alike = false;
                }
                var (s, t) = (Look(mine, true, p.Style), Look(excel, false, q.Style));
                for (var part = 0; part < s.Length; part++)
                {
                    if (s[part] == t[part])
                        continue;
                    result.Differ(Parts[part], $"{cell}: {s[part]}, Excel {t[part]}");
                    alike = false;
                }
                if (alike)
                    result.Same++;
                i++;
                j++;
            }
            var (h, k) = (a.RowHeight(r), b.RowHeight(r));
            if ((x != null || y != null) && Math.Abs(h - k) > 0.001)
                result.Differ("rows", $"row {r + 1}: {h}, Excel {k}");
        }

        static string Short(Cell cell) => cell.Kind == ValueKind.Text ? $"\"{cell.TextItem}\"" : $"{cell.Kind} {cell.Value}";

        /// <summary>The same value: a text by its first 255 characters, those apart that the code page lacks.</summary>
        static bool SameValue(in Cell p, in Cell q)
        {
            if (p.Kind != q.Kind)
                return false;
            if (p.Kind != ValueKind.Text)
                return p.Number.Equals(q.Number) || double.IsNaN(p.Number) && double.IsNaN(q.Number);
            var (mine, excel) = (p.TextItem?.ToString() ?? "", q.TextItem?.ToString() ?? "");
            if (excel.Length > 255)
                excel = excel[..255];
            if (mine.Length != excel.Length)
                return false;
            for (var i = 0; i < mine.Length; i++)
            {
                if (mine[i] != excel[i] && Western.GetString(Western.GetBytes(excel[i].ToString())) == excel[i].ToString())
                    return false;
            }
            return true;
        }

        static readonly string[] Parts = ["number formats", "fonts", "fills", "borders", "alignment", "protection"];

        /// <summary>What a format says of what the version holds.</summary>
        string[] Look(Workbook book, bool own, int index)
        {
            if (looks.TryGetValue((own, index), out var look))
                return look;
            var format = book.Styles.CellFormat(index);
            string Color(StyleColor? color) => color is { } c && book.Styles.Resolve(c) is { } rgb ? rgb.ToString("X8", CultureInfo.InvariantCulture)[2..] : "auto";
            var font = format.Font;
            var fontText = $"{font.Name} {font.Size.ToString(CultureInfo.InvariantCulture)}{(font.Bold ? " b" : "")}{(font.Italic ? " i" : "")}{(font.Strike ? " s" : "")}{(font.Underline != UnderlineStyle.None ? " u" : "")} {Color(font.Color)}";
            var fill = format.Fill;
            var fillText = fill.Pattern == FillPattern.None ? "none" : version == 2 ? "shaded" : $"{fill.Pattern} {Color(fill.Foreground)} {Color(fill.Background)}";
            var border = format.Border;
            string Edge(BorderEdge edge) => edge.Style == BorderStyle.None ? "-" : version == 2 ? "+" : $"{edge.Style} {Color(edge.Color)}";
            var borderText = $"l {Edge(border.Left)}; r {Edge(border.Right)}; t {Edge(border.Top)}; b {Edge(border.Bottom)}";
            var alignment = format.Alignment;
            var alignmentText = version switch
            {
                2 => alignment.Horizontal.ToString(),
                3 => $"{alignment.Horizontal}{(alignment.WrapText ? " wrap" : "")}",
                _ => $"{alignment.Horizontal} {alignment.Vertical}{(alignment.WrapText ? " wrap" : "")} rotation {alignment.TextRotation}",
            };
            var protectionText = $"{(format.Protection.Locked ? "locked" : "unlocked")}{(format.Protection.Hidden ? " hidden" : "")}";
            return looks[(own, index)] = [XlsCheck.FormatCode(format), fontText, fillText, borderText, alignmentText, protectionText];
        }
    }
}
