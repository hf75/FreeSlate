using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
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
                        var bytes = File.ReadAllBytes(file);
                        using var mine = Loaded(bytes);
                        result.Opened = true;
                        var whole = sheet <= excel.Sheets.Count && Comparison.Whole(excel.Sheets[sheet - 1]);
                        if (whole)
                            new Comparison(mine, excel, version, bytes, Formulas(bytes), result).Sheet(mine.Sheets[0], excel.Sheets[sheet - 1]);
                        result.Line = !whole ? "opened, not held: Excel hands out a part of the sheet" : result.Differences.Count == 0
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

    /// <summary>The cells the file has a formula for: Excel gives those of functions the version lacks as values alone.</summary>
    static HashSet<(int, int)> Formulas(byte[] bytes)
    {
        var cells = new HashSet<(int, int)>();
        for (var at = 0; at + 8 <= bytes.Length; at += 4 + BitConverter.ToUInt16(bytes, at + 2))
        {
            if (BitConverter.ToUInt16(bytes, at) is 0x0006 or 0x0206 or 0x0406)
                cells.Add((BitConverter.ToUInt16(bytes, at + 4), BitConverter.ToUInt16(bytes, at + 6)));
        }
        return cells;
    }

    static Workbook Loaded(byte[] bytes)
    {
        var book = Workbook.Open(bytes);
        foreach (var sheet in book.Sheets)
            sheet.Load();
        return book;
    }

    /// <summary>One sheet against Excel's, by what the version holds.</summary>
    sealed class Comparison(Workbook mine, Workbook excel, int version, byte[] file, HashSet<(int, int)> formulas, Result result)
    {
        static readonly Encoding Western = CodePagesEncodingProvider.Instance.GetEncoding(1252)!;

        readonly Dictionary<(bool, int), string[]> looks = [];

        /// <summary>Whether Excel hands out the whole sheet: of one whose filter hides rows it does the others, one below the other.</summary>
        public static bool Whole(Worksheet excel) =>
            excel.Sections.All(s => s.Name != "autoFilter") || !Enumerable.Range(0, excel.Cells.RowCount).Any(excel.IsRowHidden);

        public void Sheet(Worksheet a, Worksheet b)
        {
            for (var r = 0; r < Math.Min(Math.Max(a.Cells.RowCount, b.Cells.RowCount), 16384); r++)
                Line(r, a.Cells.Row(r), b.Cells.Row(r), a, b);
            var (set, excelSet) = (Set(a), Set(b));
            // Columns nobody set are as wide as the standard of the Excel that shows them. For its version 2 Excel leaves
            // some widths out, among them that of hidden columns.
            var columns = Enumerable.Range(0, 256).Where(c => set[c] != null || version > 2 && excelSet[c] != null)
                .Select(c => (Column: c, Mine: set[c] ?? -1, Excel: excelSet[c] ?? -1)).Where(c => version > 2 || c.Excel != 0).ToList();
            // Of some sheets it writes the widths for that version in the digits of another font: all in one measure.
            var measured = version == 2 && columns.Where(c => c.Excel > 0).Select(c => c.Mine / c.Excel).ToList() is { Count: > 0 } measures && measures.Max() - measures.Min() < 0.03;
            foreach (var (column, x, y) in columns.Where(_ => !measured))
            {
                if (Math.Abs(x - y) > 0.001)
                    result.Differ("columns", $"column {column + 1}: {x}, Excel {y}");
            }
            // A name that speaks of other sheets or the workbook Excel writes as #N/A.
            var lost = mine.Names.Where(n => n.Text is "#N/A" or "=#N/A").Select(n => n.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var (names, excelNames) = (Names(mine, a, lost), Names(excel, b, lost));
            foreach (var name in names.Except(excelNames))
                result.Differ("names", $"{name}, Excel has not");
            // The names of the workbook that do not speak of the sheet Excel leaves out.
            foreach (var name in excelNames.Except(names).Where(n => file.AsSpan().IndexOf(Western.GetBytes(n[..n.IndexOf('=')])) >= 0))
                result.Differ("names", $"Excel has {name}");
        }

        /// <summary>
        /// The text of a formula as the version can say it: Excel 2 and 3 keep no blanks, and to a sheet of Excel 2 the
        /// workbook's others are other files.
        /// </summary>
        string Said(string text)
        {
            if (version == 2)
                text = Regex.Replace(text, @"\[\d+\]", "");
            return version < 4 ? text.Replace(" ", "", StringComparison.Ordinal).Replace("\n", "", StringComparison.Ordinal) : text;
        }

        /// <summary>The columns that have a width of their own, and that width as the file gives it; 0 for hidden ones.</summary>
        static double?[] Set(Worksheet sheet)
        {
            var set = new double?[256];
            foreach (var section in sheet.Sections.Where(s => s.Name == "cols" && s.Markup != null))
            {
                foreach (Match column in Regex.Matches(section.Markup!, "<(?:\\w+:)?col\\b[^>]*>"))
                {
                    double Number(string name) => Regex.Match(column.Value, $" {name}=\"([\\d.]+)\"") is { Success: true } given ? double.Parse(given.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
                    if (Number("customWidth") != 0 || Number("hidden") != 0)
                        set.AsSpan(Math.Clamp((int)Number("min") - 1, 0, 255)..Math.Clamp((int)Number("max"), 1, 256)).Fill(Number("hidden") != 0 ? 0 : Number("width"));
                }
            }
            return set;
        }

        /// <summary>
        /// The names a sheet sees that speak of it alone: the only ones that a file of one sheet can have. For version 2
        /// Excel writes those that speak of another sheet as well, without a word of it. The sheet itself has no name in the
        /// file, and none here. Names Excel makes up when it hands out a sheet (_1_AL2D663065, _1_PL3E0E4199, and those of
        /// scenarios) are no names of the workbook.
        /// </summary>
        List<string> Names(Workbook book, Worksheet sheet, HashSet<string> lost)
        {
            string Of(string text) => Said(text.Replace($"'{sheet.Name.Replace("'", "''", StringComparison.Ordinal)}'!", "", StringComparison.Ordinal).Replace(sheet.Name + "!", "", StringComparison.Ordinal));
            return [.. book.Names.Where(n => (n.Sheet == null || n.Sheet == sheet) && !lost.Contains(n.Name) && !Regex.IsMatch(n.Name, "^(_1_[AP]L[0-9A-F]{8}|_scenchg\\d+|scen_(change|num|name\\d+|user\\d+|value\\d+))$"))
                .Select(n => $"{n.Name}={(version == 2 ? Regex.Replace(Of(n.Text), @"[\w.]+!", "").Replace("XF", "I", StringComparison.Ordinal).Replace("1048576", "16384", StringComparison.Ordinal) : Of(n.Text))}")
                .Order(StringComparer.Ordinal)];
        }

        /// <summary>
        /// Whether the file has the rows' heights, the fonts' flags and the formats Excel gives a cell: for version 2 it
        /// leaves some of them out.
        /// </summary>
        bool Has(int part, string look) => version > 2 || part switch
        {
            0 => file.AsSpan().IndexOf(Western.GetBytes(look)) >= 0,
            1 => !look.Contains(" b ", StringComparison.Ordinal) || records.Any(x => x.Type == 0x31 && (file[x.At + 6] & 1) != 0),
            _ => true,
        };

        /// <summary>The records of the file, which is one stream of them.</summary>
        readonly List<(int Type, int At)> records = Records(file);

        static List<(int Type, int At)> Records(byte[] file)
        {
            var list = new List<(int, int)>();
            for (var at = 0; at + 4 <= file.Length; at += 4 + BitConverter.ToUInt16(file, at + 2))
                list.Add((BitConverter.ToUInt16(file, at), at));
            return list;
        }

        static readonly Row Nothing = new OwnRow();

        /// <summary>How a place without a cell looks: as its row, or as its column.</summary>
        string[] Under(Workbook book, bool own, Worksheet sheet, Row row, int column) =>
            Look(book, own, (row.Flags & RowFlags.CustomFormat) != 0 ? row.Style : sheet.ColumnStyle(column));

        static bool Alike(string[] mine, string[] excel) => mine.Zip(excel).All(pair => Alike(pair.First, pair.Second));

        /// <summary>The same look, where <c>*</c> in Excel's stands for a color the version has not.</summary>
        static bool Alike(string mine, string excel)
        {
            if (mine == excel)
                return true;
            if (!excel.Contains('*'))
                return false;
            var (left, right) = (mine.Split(' '), excel.Split(' '));
            return left.Length == right.Length && left.Zip(right).All(pair => pair.First == pair.Second || pair.Second == "*" || pair.Second == "*;");
        }

        void Line(int r, Row? one, Row? other, Worksheet a, Worksheet b)
        {
            var (x, y) = (one ?? Nothing, other ?? Nothing);
            var (i, j) = (0, 0);
            var (left, right) = (x.Count, y.Count);
            while (i < left || j < right)
            {
                // A blank cell the other has not is none where that looks the same there.
                if (j >= right || i < left && x.Cells[i].Column < y.Cells[j].Column)
                {
                    if (x.Cells[i] is not { Kind: ValueKind.Empty, Formula: null })
                        result.Differ("values", $"{new CellRef(r, x.Cells[i].Column)} {x.Cells[i].Value} not in Excel's");
                    else if (!Alike(Look(mine, true, x.Cells[i].Style), Under(excel, false, b, y, x.Cells[i].Column)))
                        result.Differ("blank cells", $"{new CellRef(r, x.Cells[i].Column)}: {string.Join(" | ", Look(mine, true, x.Cells[i].Style))}, Excel's place {string.Join(" | ", Under(excel, false, b, y, x.Cells[i].Column))}");
                    i++;
                    continue;
                }
                if (y.Cells[j].Column > 255)
                    break;
                if (i >= left || x.Cells[i].Column > y.Cells[j].Column)
                {
                    if (y.Cells[j] is not { Kind: ValueKind.Empty, Formula: null })
                        result.Differ("values", $"{new CellRef(r, y.Cells[j].Column)} only in Excel's: {y.Cells[j].Value}");
                    else if (!Alike(Under(mine, true, a, x, y.Cells[j].Column), Look(excel, false, y.Cells[j].Style)))
                        result.Differ("blank cells", $"{new CellRef(r, y.Cells[j].Column)}: place {string.Join(" | ", Under(mine, true, a, x, y.Cells[j].Column))}, Excel's {string.Join(" | ", Look(excel, false, y.Cells[j].Style))}");
                    j++;
                    continue;
                }
                ref readonly var p = ref x.Cells[i];
                ref readonly var q = ref y.Cells[j];
                var cell = new CellRef(r, p.Column).ToString();
                result.Cells++;
                var alike = true;
                if (!SameValue(p, q, formulas.Contains((r, p.Column))))
                {
                    result.Differ("values", $"{cell}: {Short(p)}, Excel {Short(q)}");
                    alike = false;
                }
                var (f, g) = (p.Formula, q.Formula);
                // Excel writes #N/A in place of the formulas of a shared one and of those that ask other workbooks, and the
                // value alone of others: they are lost.
                if (f != null && FormulaText.At(f, r, p.Column) == "#N/A" || !formulas.Contains((r, p.Column)))
                {
                }
                else if ((f == null) != (g == null))
                {
                    result.Differ("formulas", $"{cell}: {(f == null ? "none" : FormulaText.At(f, r, p.Column))}, Excel {(g == null ? "none" : FormulaText.At(g, r, q.Column))}");
                    alike = false;
                }
                else if (f != null && g != null && Said(FormulaText.At(f, r, p.Column)) is var mineText && Said(FormulaText.At(g, r, q.Column)) is var excelText && mineText != excelText)
                {
                    result.Differ("formulas", $"{cell}: {mineText}, Excel {excelText}");
                    alike = false;
                }
                var (s, t) = (Look(mine, true, p.Style), Look(excel, false, q.Style));
                for (var part = 0; part < s.Length; part++)
                {
                    if (Alike(s[part], t[part]) || !Has(part, t[part]))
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
            // Heights Excel finds by the contents it gives in the measure of the picture it hands out; those set by hand count.
            if ((y.Flags & (RowFlags.CustomHeight | RowFlags.Hidden)) != 0 && Math.Abs(h - k) > 0.001
                && (version > 2 || records.Any(x => x.Type == 0x08 && BitConverter.ToUInt16(file, x.At + 4) == r)))
                result.Differ("rows", $"row {r + 1}: {h}, Excel {k}");
        }

        static string Short(Cell cell) => cell.Kind == ValueKind.Text ? $"\"{cell.TextItem}\"" : $"{cell.Kind} {cell.Value}";

        /// <summary>The same value: a text by its first 255 characters, those apart that the code page lacks.</summary>
        bool SameValue(in Cell p, in Cell q, bool formula)
        {
            // Excel writes FALSE and #NULL! as zeros for its version 2 where a formula gives them.
            if (version == 2 && formula && p is { Kind: ValueKind.Number, Number: 0 } && (q.Kind == ValueKind.Logical || q.Kind == ValueKind.Error) && q.Value.ToString() is "FALSE" or "#NULL!")
                return true;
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
            // The versions have the first sixteen colors of the palette and the system's two, Excel 2 the first eight: what
            // Excel writes for others says nothing, nor does it for those of a workbook's own palette, which it leaves out.
            string Color(StyleColor? color) => color is not { } c || c.Kind == ColorKind.Automatic || c.Index > 63 ? "auto"
                : !own && (c.Index < 8 || c.Index > (version == 2 ? 15 : 23) || book.Styles.Resolve(c) != Palette.Default[c.Index]) ? "*" : $"#{(c.Index < 8 ? c.Index + 8 : c.Index)}";
            // Of a fill Excel writes the last five bits of the number: 0 and 1 for the two of the system, 15 for the light
            // gray 47 that it reads as 22 in the workbook.
            string Shade(StyleColor? color, int system) => own && color?.Index == system ? "auto" : own && color?.Index == 15 ? "#22" : Color(color);
            var font = format.Font;
            var fontText = $"{font.Name} {font.Size.ToString(CultureInfo.InvariantCulture)}{(font.Bold ? " b" : "")}{(font.Italic ? " i" : "")}{(font.Strike ? " s" : "")}{(font.Underline is UnderlineStyle.Single or UnderlineStyle.Double ? " u" : "")} {Color(font.Color)}";
            var fill = format.Fill;
            var fillText = fill.Pattern == FillPattern.None ? "none" : version == 2 ? "shaded"
                : fill.Pattern == FillPattern.Solid ? $"Solid {Shade(fill.Foreground, 0)}" : $"{fill.Pattern} {Shade(fill.Foreground, 0)} {Shade(fill.Background, 1)}";
            var border = format.Border;
            string Edge(BorderEdge edge) => edge.Style == BorderStyle.None ? "-" : version == 2 ? "+" : $"{edge.Style} {Color(edge.Color)}";
            var borderText = $"l {Edge(border.Left)}; r {Edge(border.Right)}; t {Edge(border.Top)}; b {Edge(border.Bottom)}";
            var alignment = format.Alignment;
            // Excel 2 centers what goes across several cells in its own, Excel 3 has it as any other.
            var horizontal = own ? alignment.Horizontal : (version, alignment.Horizontal) switch
            {
                (2, HorizontalAlignment.CenterContinuous) => HorizontalAlignment.Center,
                (3, HorizontalAlignment.CenterContinuous) or (2 or 3, HorizontalAlignment.Justify or HorizontalAlignment.Distributed) => HorizontalAlignment.General,
                var (_, other) => other,
            };
            var alignmentText = version switch
            {
                2 => horizontal.ToString(),
                3 => $"{horizontal}{(alignment.WrapText && horizontal == alignment.Horizontal ? " wrap" : "")}",
                _ => $"{alignment.Horizontal} {alignment.Vertical}{(alignment.WrapText ? " wrap" : "")} rotation {alignment.TextRotation}",
            };
            var protectionText = $"{(format.Protection.Locked ? "locked" : "unlocked")}{(format.Protection.Hidden ? " hidden" : "")}";
            return looks[(own, index)] = [XlsCheck.FormatCode(format).Replace("\\-", "-", StringComparison.Ordinal), fontText, fillText, borderText, alignmentText, protectionText];
        }
    }
}
