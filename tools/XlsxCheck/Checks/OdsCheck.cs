using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Edits;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// The engine's reading and writing of OpenDocument spreadsheets held against Excel's (the answers of `ods truth`):
/// reading, each file the engine opens is compared with the workbook Excel saved as .xlsx after opening it, cell by
/// cell (value, formula, number format, font, fill, border, alignment) and in what the sheets say besides (names,
/// merged cells, links, notes, validations, conditional formats, columns, rows, the window).
/// </summary>
public static partial class OdsCheck
{
    /// <summary>The kinds of differences the reading check counts, in the order it reports them.</summary>
    static readonly string[] CellKinds = ["value", "formula", "number format", "font", "fill", "border", "alignment", "protection"];

    /// <summary>The kinds of the facts of a saved workbook (see <see cref="Facts"/>) the check compares.</summary>
    static readonly string[] FactKinds = ["sheets", "names", "merge", "link", "comment", "note", "dv", "dvx", "cf", "cfx", "filter", "table", "anchor", "chart", "breaks"];

    public static int Read(List<string> filters, bool verbose)
    {
        var items = OdsBooks.Chosen().Select(n => "corpus/" + n).Concat(OdsBooks.Projects().Select(n => "projects/" + n))
            .Where(k => filters.Count == 0 || filters.Any(f => k.Contains(f, StringComparison.OrdinalIgnoreCase))).ToList();
        var report = new List<string>();
        var counts = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var patterns = new Dictionary<string, (int Count, string Example)>(StringComparer.Ordinal);
        int files = 0, excelFailed = 0, engineFailed = 0, alike = 0, compared = 0, tooLarge = 0;
        long cells = 0, cellsSame = 0, late = 0, normal = 0;
        foreach (var key in items)
        {
            var folder = OdsBooks.Folder(key);
            var answerPath = Path.Combine(folder, "answer.json");
            if (!File.Exists(answerPath))
                continue;
            files++;
            var corpus = key.StartsWith("corpus/", StringComparison.Ordinal);
            var input = corpus ? Path.Combine(folder, "excel.ods") : OdsBooks.ProjectFile(key["projects/".Length..]);
            var reference = Path.Combine(folder, "excel.xlsx");
            if (!File.Exists(reference) || !File.Exists(input))
            {
                excelFailed++;
                continue;
            }
            Workbook mine, theirs;
            byte[] mineBytes, theirBytes = File.ReadAllBytes(reference);
            try
            {
                mine = Repo.Opened(File.ReadAllBytes(input), FreeSlate.Xlsx.WorkbookFormat.OpenDocument);
                mineBytes = mine.ToArray();
            }
            catch (Exception e) when (e is InvalidDataException or FormatException or PasswordException or KeyNotFoundException or InvalidOperationException
                                          or ArgumentException or IndexOutOfRangeException or NullReferenceException or System.Xml.XmlException or OverflowException)
            {
                engineFailed++;
                report.Add($"{key}: engine failed: {e.GetType().Name}: {e.Message}");
                continue;
            }
            // Sheets beyond what the check holds in memory as markup are not compared (Excel writes some files' styled rows cell by cell).
            if (SheetBytes(theirBytes) + SheetBytes(mineBytes) > MaxSheetBytes)
            {
                tooLarge++;
                report.Add($"{key}: too large to compare");
                continue;
            }
            theirs = Workbook.Open(theirBytes);
            compared++;
            var differences = new List<string>();
            var kinds = new HashSet<string>(StringComparer.Ordinal);
            var perKind = new Dictionary<string, int>(StringComparer.Ordinal);
            void Count(string kind, string line, string? pattern = null)
            {
                counts[kind] = counts.GetValueOrDefault(kind) + 1;
                kinds.Add(kind);
                // The report keeps a few of each kind for each file, the patterns all of them.
                if ((perKind[kind] = perKind.GetValueOrDefault(kind) + 1) <= 40)
                    differences.Add(line);
                var shape = kind + "\t" + (pattern ?? line[(line.IndexOf(':') + 1)..].Trim());
                if (!patterns.TryGetValue(shape, out var seen))
                    patterns[shape] = (1, key + " " + line[..Math.Max(0, line.IndexOf(' '))]);
                else
                    patterns[shape] = (seen.Count + 1, seen.Example);
            }
            // Cells: those either file writes (with a value, a formula or a format of their own).
            var mineSheets = Sheets(mineBytes);
            var theirSheets = Sheets(theirBytes);
            var hidden = DefaultHidden(input);
            var theirNormal = hidden ? Describe(Blank(theirBytes), 0, 0) : [];
            for (var s = 0; s < Math.Min(mine.Sheets.Count, theirs.Sheets.Count); s++)
            {
                var (a, b) = (mine.Sheets[s], theirs.Sheets[s]);
                var positions = new SortedSet<(int Row, int Column)>();
                foreach (var markup in new[] { s < mineSheets.Count ? mineSheets[s].Root : null, s < theirSheets.Count ? theirSheets[s].Root : null })
                {
                    var data = markup?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetData");
                    foreach (var c in data?.Elements().SelectMany(r => r.Elements()) ?? [])
                    {
                        if ((string?)c.Attribute("r") is { } r && CellRef.TryParse(r, out var at))
                            positions.Add((at.Row, at.Column));
                    }
                }
                foreach (var (row, column) in positions)
                {
                    var at = $"{b.Name}!{new CellRef(row, column)}";
                    var mineCell = Describe(a, row, column);
                    var theirCell = Describe(b, row, column);
                    cells++;
                    var same = true;
                    for (var k = 0; k < CellKinds.Length; k++)
                    {
                        if (mineCell[k] != theirCell[k])
                        {
                            // A formula that takes one cell of a range Excel writes with SINGLE (@), which it is without it too in these files.
                            if (k == 1 && theirCell[1].Contains("_xlfn.SINGLE(", StringComparison.Ordinal) && Bare(theirCell[1]) == Bare(mineCell[1]))
                                continue;
                            // Until it calculates Excel holds 0 for a formula that names a sheet or a name, and an empty text for one the
                            // file has no value for; the engine keeps what the file says.
                            if (k == 0 && theirCell[0] is "n 0" or "s " or "empty" && (theirCell[1].Length > 0 || b.HasFormula(row, column) || b.Arrays.Any(x => x.Value.Range.Contains(row, column))))
                            {
                                late++;
                                continue;
                            }
                            // Where a style of another family named Default stands before the cells' own, Excel takes the one or the other for the
                            // cells, for no reason that shows (two files of one program that differ in a word go apart); the engine takes the cells'.
                            if (hidden && k >= 2 && theirCell[k] == theirNormal[k])
                            {
                                normal++;
                                continue;
                            }
                            same = false;
                            Count(CellKinds[k], $"{at} {CellKinds[k]}: Excel {theirCell[k]}, engine {mineCell[k]}",
                                k <= 1 ? null : $"Excel {theirCell[k]}, engine {mineCell[k]}");
                        }
                    }
                    if (same)
                        cellsSame++;
                }
            }
            // What the sheets say besides.
            var mineFacts = Facts.Read(mineBytes);
            var theirFacts = Facts.Read(theirBytes);
            Level(mineFacts, theirFacts);
            foreach (var kind in FactKinds)
            {
                var keys = mineFacts.Keys.Concat(theirFacts.Keys).Where(k => k.StartsWith(kind + "\t", StringComparison.Ordinal)).Distinct().Order(StringComparer.Ordinal);
                foreach (var factKey in keys)
                {
                    var x = mineFacts.GetValueOrDefault(factKey) ?? [];
                    var y = theirFacts.GetValueOrDefault(factKey) ?? [];
                    var onlyExcel = y.Except(x).ToList();
                    var onlyEngine = x.Except(y).ToList();
                    if (onlyExcel.Count + onlyEngine.Count == 0)
                        continue;
                    var sheet = factKey[(kind.Length + 1)..];
                    Count(kind, $"{kind} {sheet}: Excel {string.Join("; ", onlyExcel.Take(8))}{(onlyExcel.Count > 8 ? $" (+{onlyExcel.Count - 8})" : "")}, engine {string.Join("; ", onlyEngine.Take(8))}{(onlyEngine.Count > 8 ? $" (+{onlyEngine.Count - 8})" : "")}");
                }
            }
            Layout(mine, theirs, mineSheets, theirSheets, (kind, line) => Count(kind, line));
            if (differences.Count == 0)
                alike++;
            else
                report.Add($"{key}: {string.Join(", ", kinds.Order(StringComparer.Ordinal))}\n      " + string.Join("\n      ", differences));
        }
        var output = Path.Combine(OdsBooks.Root, "read.txt");
        Directory.CreateDirectory(OdsBooks.Root);
        File.WriteAllLines(output, report);
        // The differences by what they are, the most frequent first, with a file and cell they are found in.
        File.WriteAllLines(Path.Combine(OdsBooks.Root, "read-patterns.txt"), patterns.GroupBy(p => p.Key[..p.Key.IndexOf('\t')])
            .SelectMany(g => g.OrderByDescending(p => p.Value.Count).Take(400).Select(p => $"{p.Value.Count,8} {p.Key}  [{p.Value.Example}]")));
        foreach (var line in report.Take(verbose ? int.MaxValue : 40))
            Console.WriteLine(verbose ? line : line.Split('\n')[0]);
        Console.WriteLine($"ods read: {files} files, Excel opened {files - excelFailed}, engine opened {compared + tooLarge} ({engineFailed} failed, {tooLarge} too large to compare), {alike} alike; "
                          + $"{cells} cells, {cellsSame} the same, {late} values Excel has yet to calculate, {normal} looks of its default style instead of the cells'; differences: {string.Join(", ", counts.Select(c => $"{c.Key} {c.Value}"))}");
        Console.WriteLine($"  all differences: {output}");
        return compared == alike && engineFailed == 0 ? 0 : 1;
    }

    /// <summary>A formula without the mark that it takes one cell of a range, and without parentheses.</summary>
    static string Bare(string formula) =>
        formula.Replace("_xlfn.SINGLE", "", StringComparison.Ordinal).Replace("(", "", StringComparison.Ordinal).Replace(")", "", StringComparison.Ordinal);

    /// <summary>Whether a style of another family named Default stands before the cells' style Default in a file.</summary>
    static bool DefaultHidden(string path)
    {
        try
        {
            using var zip = System.IO.Compression.ZipFile.OpenRead(path);
            if (zip.GetEntry("styles.xml") is not { } entry)
                return false;
            using var stream = entry.Open();
            var first = XDocument.Load(stream).Descendants().FirstOrDefault(e => e.Name.LocalName == "style" && e.Attributes().Any(a => a.Name.LocalName == "name" && a.Value == "Default"));
            return first != null && first.Attributes().FirstOrDefault(a => a.Name.LocalName == "family")?.Value != "table-cell";
        }
        catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException)
        {
            return false;
        }
    }

    /// <summary>A sheet of a workbook's styles without a cell in it: its cells have the look of the first format.</summary>
    static Worksheet Blank(byte[] bytes) => Workbook.Open(bytes).AddSheet("Blank of the check");

    /// <summary>
    /// Takes away what the two workbooks say in other words only: a sheet's own filter, of which Excel makes a table of the name the
    /// file has for it; the breaks, which Excel does not take from these files; the anchors of drawings, by one cell or by
    /// two, to a pixel; a cell as a range of one.
    /// </summary>
    static void Level(SortedDictionary<string, List<string>> mine, SortedDictionary<string, List<string>> theirs)
    {
        foreach (var key in theirs.Keys.Where(k => k.StartsWith("table\t", StringComparison.Ordinal)).ToList())
        {
            var sheet = key["table\t".Length..];
            foreach (var table in theirs[key].Where(t => t.StartsWith("__Anonymous_Sheet_DB__", StringComparison.Ordinal)).ToList())
            {
                theirs[key].Remove(table);
                if (mine.TryGetValue("filter\t" + sheet, out var filters))
                    filters.RemoveAll(f => f == "filter " + table.Split(' ')[1]);
            }
        }
        foreach (var key in mine.Keys.Where(k => k.StartsWith("breaks\t", StringComparison.Ordinal) && !theirs.ContainsKey(k)).ToList())
            mine.Remove(key);
        foreach (var facts in new[] { mine, theirs })
        {
            foreach (var key in facts.Keys.Where(k => k.StartsWith("chart\t", StringComparison.Ordinal)).ToList())
                facts[key] = [.. facts[key].Select(c => OneCell().Replace(c, "$1"))];
        }
        // A drawing without a name of its own has the one the program gives, by its language.
        foreach (var facts in new[] { mine, theirs })
        {
            foreach (var key in facts.Keys.Where(k => k.StartsWith("chart\t", StringComparison.Ordinal) || k.StartsWith("anchor\t", StringComparison.Ordinal)).ToList())
                facts[key] = [.. facts[key].Select(c => c.StartsWith("Diagramm ", StringComparison.Ordinal) ? "Chart " + c["Diagramm ".Length..] : c)];
        }
        foreach (var key in theirs.Keys.Where(k => k.StartsWith("anchor\t", StringComparison.Ordinal)))
        {
            foreach (var anchor in theirs[key].ToList())
            {
                static (string Name, long[] Place)? Read(string anchor)
                {
                    var parts = anchor.Split('|');
                    var from = parts.FirstOrDefault(p => p.StartsWith("from ", StringComparison.Ordinal));
                    return from == null ? null : (parts[0], [.. from["from ".Length..].Split(',').Select(long.Parse)]);
                }
                if (Read(anchor) is not var (name, place) || !mine.TryGetValue(key, out var others))
                    continue;
                var other = others.Find(o => Read(o) is var (called, at) && called == name && at[0] == place[0] && at[2] == place[2] && Math.Abs(at[1] - place[1]) <= 9525 && Math.Abs(at[3] - place[3]) <= 9525);
                if (other == null)
                    continue;
                others.Remove(other);
                theirs[key].Remove(anchor);
            }
        }
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"(\$[A-Z]+\$[0-9]+):\1(?![0-9])")]
    private static partial System.Text.RegularExpressions.Regex OneCell();

    static RangeRef? Union(RangeRef? a, RangeRef? b)
    {
        if (a == null)
            return b;
        if (b == null)
            return a;
        var (x, y) = (a.Value, b.Value);
        return new RangeRef(Math.Min(x.Row, y.Row), Math.Min(x.Column, y.Column), Math.Max(x.LastRow, y.LastRow), Math.Max(x.LastColumn, y.LastColumn));
    }

    /// <summary>A cell as the check compares it, one text for each of <see cref="CellKinds"/>.</summary>
    static string[] Describe(Worksheet sheet, int row, int column)
    {
        var value = sheet[row, column];
        var shown = value.Kind switch
        {
            ValueKind.Number => "n " + Oracle.Exact(value.Number),
            ValueKind.Text => "s " + Compact(value.Text),
            ValueKind.Logical => "b " + (value.Logical ? "TRUE" : "FALSE"),
            ValueKind.Error => "e " + CellErrors.Text(value.Error),
            _ => "empty",
        };
        var format = sheet.Style(row, column);
        var font = format.Font;
        var fill = format.Fill;
        var border = format.Border;
        var alignment = format.Alignment;
        return
        [
            shown,
            sheet.Formula(row, column) ?? "",
            format.NumberFormatCode.Replace("\"", "", StringComparison.Ordinal).Replace("\\", "", StringComparison.Ordinal),
            $"{font.Name} {font.Size.ToString(CultureInfo.InvariantCulture)}{(font.Bold ? " b" : "")}{(font.Italic ? " i" : "")}{(font.Strike ? " s" : "")}"
            + $"{(font.Underline != UnderlineStyle.None ? " u" + font.Underline : "")}{(font.VerticalAlign != FontVerticalAlign.Baseline ? " " + font.VerticalAlign : "")}"
            + $"{(font.Outline ? " outline" : "")}{(font.Shadow ? " shadow" : "")} {Ink(font.Color)}",
            fill.Pattern == FillPattern.None ? "none" : $"{fill.Pattern} {Color(fill.Foreground)} {Color(fill.Background)}{(fill.Gradient != null ? " gradient" : "")}",
            $"{Edge(border.Left)} {Edge(border.Right)} {Edge(border.Top)} {Edge(border.Bottom)}{(border.DiagonalUp || border.DiagonalDown ? $" diagonal {(border.DiagonalUp ? "up" : "")}{(border.DiagonalDown ? "down" : "")} {Edge(border.Diagonal)}" : "")}",
            $"{alignment.Horizontal} {alignment.Vertical}{(alignment.WrapText ? " wrap" : "")}{(alignment.ShrinkToFit ? " shrink" : "")}"
            + $"{(alignment.Indent != 0 ? " indent " + alignment.Indent : "")}{(alignment.TextRotation != 0 ? " rotation " + alignment.TextRotation : "")}{(alignment.ReadingOrder != 0 ? " order " + alignment.ReadingOrder : "")}",
            $"{(format.Protection.Locked ? "locked" : "unlocked")}{(format.Protection.Hidden ? " hidden" : "")}{(format.QuotePrefix ? " quote" : "")}",
        ];
    }

    static string Edge(BorderEdge edge) => edge.Style == BorderStyle.None ? "-" : $"{edge.Style}:{Color(edge.Color)}";

    /// <summary>The color of letters: Excel gives those the file leaves to the program the theme's black, which are automatic here.</summary>
    static string Ink(StyleColor? color) => color is { Kind: ColorKind.Theme, Value: 1, Tint: 0 } ? "auto" : Color(color);

    /// <summary>A color as the check compares it: automatic for none, else its kind and value (theme colors with their tint).</summary>
    static string Color(StyleColor? color) => color switch
    {
        null => "auto",
        { Kind: ColorKind.Rgb } c => "#" + (c.Value & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture),
        { Kind: ColorKind.Indexed, Value: 64 } => "auto",
        { } c => $"{c.Kind}{c.Value}{(c.Tint != 0 ? "~" + c.Tint.ToString("0.###", CultureInfo.InvariantCulture) : "")}",
    };

    /// <summary>A text as the report shows it: short, its line breaks written out.</summary>
    static string Compact(string text)
    {
        var shown = text.Replace("\r", "\\r", StringComparison.Ordinal).Replace("\n", "\\n", StringComparison.Ordinal).Replace("\t", "\\t", StringComparison.Ordinal);
        return shown.Length > 60 ? shown[..60] + "…" : shown;
    }

    /// <summary>The columns, rows and windows of the sheets: widths in pixels, heights, what is hidden, outline levels, the default sizes, panes, zoom, grid.</summary>
    static void Layout(Workbook mine, Workbook theirs, List<(string Name, XElement Root)> a, List<(string Name, XElement Root)> b, Action<string, string> count)
    {
        for (var s = 0; s < Math.Min(Math.Min(a.Count, b.Count), Math.Min(mine.Sheets.Count, theirs.Sheets.Count)); s++)
        {
            var name = b[s].Name;
            var (x, y) = (a[s].Root, b[s].Root);
            XElement? Child(XElement root, string local) => root.Elements().FirstOrDefault(e => e.Name.LocalName == local);
            string Attribute(XElement? element, string attribute) => (string?)element?.Attribute(attribute) ?? "";
            // The default sizes.
            var (fx, fy) = (Child(x, "sheetFormatPr"), Child(y, "sheetFormatPr"));
            foreach (var attribute in new[] { "defaultColWidth", "defaultRowHeight", "baseColWidth", "customHeight", "outlineLevelRow", "outlineLevelCol" })
            {
                if (Attribute(fx, attribute) != Attribute(fy, attribute))
                    count("sheet format", $"{name} {attribute}: Excel {Attribute(fy, attribute)}, engine {Attribute(fx, attribute)}");
            }
            // The window.
            var (vx, vy) = (Child(x, "sheetViews")?.Elements().FirstOrDefault(), Child(y, "sheetViews")?.Elements().FirstOrDefault());
            foreach (var attribute in new[] { "tabSelected", "showGridLines", "rightToLeft", "zoomScale", "showZeros", "showRowColHeaders" })
            {
                if (Attribute(vx, attribute) != Attribute(vy, attribute))
                    count("view", $"{name} {attribute}: Excel {Attribute(vy, attribute)}, engine {Attribute(vx, attribute)}");
            }
            var (px, py) = (vx?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane"), vy?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane"));
            var paneX = px == null ? "" : $"{Attribute(px, "xSplit")},{Attribute(px, "ySplit")} {Attribute(px, "topLeftCell")} {Attribute(px, "state")}";
            var paneY = py == null ? "" : $"{Attribute(py, "xSplit")},{Attribute(py, "ySplit")} {Attribute(py, "topLeftCell")} {Attribute(py, "state")}";
            if (paneX != paneY)
                count("view", $"{name} pane: Excel {paneY}, engine {paneX}");
            // Columns: each column's width, hidden, outline level, up to the last either gives.
            var (cx, cy) = (ColumnRuns(Child(x, "cols")), ColumnRuns(Child(y, "cols")));
            var defaultX = Attribute(fx, "defaultColWidth");
            var defaultY = Attribute(fy, "defaultColWidth");
            var last = Math.Max(cx.Count == 0 ? 0 : cx.Keys.Max(), cy.Count == 0 ? 0 : cy.Keys.Max());
            var columnDifferences = new List<string>();
            for (var c = 0; c <= last && columnDifferences.Count < 1000; c++)
            {
                var ex = cx.TryGetValue(c, out var mineColumn) ? mineColumn : $"{defaultX}";
                var ey = cy.TryGetValue(c, out var theirColumn) ? theirColumn : $"{defaultY}";
                if (ex != ey)
                    columnDifferences.Add($"{CellRef.ColumnName(c)} Excel {ey}, engine {ex}");
                else if (ex.Contains(" styled", StringComparison.Ordinal))
                {
                    // The column's format, as a cell of it without one of its own has it (the last row's).
                    var formatX = string.Join(" | ", Describe(mine.Sheets[s], Grid.Rows - 1, c)[2..]);
                    var formatY = string.Join(" | ", Describe(theirs.Sheets[s], Grid.Rows - 1, c)[2..]);
                    if (formatX != formatY)
                        columnDifferences.Add($"{CellRef.ColumnName(c)} format: Excel {formatY}, engine {formatX}");
                }
            }
            if (columnDifferences.Count > 0)
                count("columns", $"{name} columns: {string.Join("; ", columnDifferences.Take(6))}{(columnDifferences.Count > 6 ? $" (+{columnDifferences.Count - 6})" : "")}");
            // Rows: height, hidden, outline level.
            var (rx, ry) = (Rows(Child(x, "sheetData")), Rows(Child(y, "sheetData")));
            // Rows hidden to the sheet's end are one by one in Excel's file, and said once in the engine's.
            var hidden = Attribute(fx, "zeroHeight") == "1";
            var rowDifferences = new List<string>();
            foreach (var r in rx.Keys.Union(ry.Keys).Order())
            {
                var ex = rx.GetValueOrDefault(r) ?? (hidden ? " hidden" : "");
                var ey = ry.GetValueOrDefault(r) ?? "";
                if (ex != ey)
                    rowDifferences.Add($"{r} Excel {ey}, engine {ex}");
            }
            if (rowDifferences.Count > 0)
                count("rows", $"{name} rows: {string.Join("; ", rowDifferences.Take(6))}{(rowDifferences.Count > 6 ? $" (+{rowDifferences.Count - 6})" : "")}");
        }
    }

    /// <summary>The most bytes of sheet markup the reading check compares for a file, both workbooks together.</summary>
    const long MaxSheetBytes = 160L << 20;

    /// <summary>The bytes of a package's worksheets, unpacked.</summary>
    static long SheetBytes(byte[] bytes)
    {
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes), System.IO.Compression.ZipArchiveMode.Read);
        return zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)).Sum(e => e.Length);
    }

    static List<(string Name, XElement Root)> Sheets(byte[] bytes)
    {
        var list = new List<(string, XElement)>();
        using var package = OpcPackage.Open(bytes);
        var workbook = package.FirstRelationship("/", "officeDocument")?.Target ?? throw new InvalidDataException("no workbook part");
        var root = package.ReadXml(workbook).Root!;
        foreach (var sheet in root.Elements().Where(e => e.Name.LocalName == "sheets").SelectMany(e => e.Elements()))
        {
            var id = sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relation = id == null ? null : package.Relationship(workbook, id);
            if (relation is { External: false } && package.Exists(relation.Target) && relation.Is("worksheet"))
                list.Add(((string?)sheet.Attribute("name") ?? "", package.ReadXml(relation.Target).Root!));
        }
        return list;
    }

    /// <summary>Each column a cols element gives: its width, hidden, outline level.</summary>
    static Dictionary<int, string> ColumnRuns(XElement? cols)
    {
        var result = new Dictionary<int, string>();
        if (cols == null)
            return result;
        foreach (var col in cols.Elements())
        {
            var min = (int?)col.Attribute("min") ?? 1;
            var max = Math.Min((int?)col.Attribute("max") ?? min, Grid.Columns);
            var shape = $"{(string?)col.Attribute("width")}{((string?)col.Attribute("hidden") is "1" or "true" ? " hidden" : "")}{((string?)col.Attribute("outlineLevel") is { } level and not "0" ? " level " + level : "")}{((string?)col.Attribute("style") is { } style and not "0" ? " styled" : "")}";
            for (var c = min - 1; c < max; c++)
                result[c] = shape;
        }
        return result;
    }

    /// <summary>Each row that says something of itself: its height where it is its own, hidden, outline level.</summary>
    static Dictionary<int, string> Rows(XElement? data)
    {
        var result = new Dictionary<int, string>();
        if (data == null)
            return result;
        foreach (var row in data.Elements())
        {
            var height = (string?)row.Attribute("customHeight") is "1" or "true" ? (string?)row.Attribute("ht") ?? "" : "";
            var shape = $"{height}{((string?)row.Attribute("hidden") is "1" or "true" ? " hidden" : "")}{((string?)row.Attribute("outlineLevel") is { } level and not "0" ? " level " + level : "")}";
            if (shape.Length > 0 && int.TryParse((string?)row.Attribute("r"), out var r))
                result[r] = shape;
        }
        return result;
    }

    /// <summary>Opens an OpenDocument spreadsheet with the engine and saves the workbook it makes of it (to look at what the engine reads).</summary>
    public static int Convert(string input, string output)
    {
        var book = input.EndsWith(".ods", StringComparison.OrdinalIgnoreCase) ? Workbook.OpenOds(input) : Workbook.Open(input);
        book.Save(output);
        return 0;
    }
}
