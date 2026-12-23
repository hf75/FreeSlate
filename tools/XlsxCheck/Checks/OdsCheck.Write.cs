using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Excel;
using CellBorder = FreeSlate.Xlsx.Styles.CellBorder;

namespace XlsxCheck.Checks;

// Writing: workbooks saved as .ods and opened again (by the engine, or by Excel, which saves them as .xlsx) held
// against themselves, with what OpenDocument has no words for taken into account.
public static partial class OdsCheck
{
    /// <summary>What the writing check compares of a cell.</summary>
    static readonly string[] LookKinds = ["value", "formula", "shown", "font", "fill", "border", "alignment", "protection"];

    /// <summary>The cells the writing check compares of a sheet at most.</summary>
    const int MaxCells = 60_000;

    public static int Write(List<string> filters, bool verbose, bool excel, bool redo)
    {
        // Files by their paths, workbooks of the corpus by their names.
        var paths = filters.Where(File.Exists).ToList();
        var names = paths.Count == filters.Count && paths.Count > 0 ? paths : [.. paths, .. Repo.Selected(filters.Except(paths))];
        var clock = Stopwatch.StartNew();
        var folder = Path.Combine(OdsBooks.Root, excel ? "written-excel" : "written");
        Directory.CreateDirectory(folder);
        var results = new ConcurrentDictionary<string, Written>();
        if (excel)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            ExcelSession? session = null;
            try
            {
                foreach (var name in names)
                {
                    session ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
                    var of = session;
                    results[name] = WriteOne(name, (bytes, wanted) =>
                    {
                        var (from, to) = (Path.Combine(folder, "book.ods"), Path.Combine(folder, "book.xlsx"));
                        File.Delete(to);
                        File.WriteAllBytes(from, bytes);
                        var caption = OperatingSystem.IsWindows() ? OdsTruth.Resave(of, from, to) : "";
                        return (Workbook.Open(File.ReadAllBytes(to)), caption.Contains("epar", StringComparison.Ordinal) ? "repaired: " + caption : null);
                    }, true);
                    if (session.Broken)
                        session = null;
                    else if (results[name].Failed != null)
                    {
                        try { session.CloseAll(); }
                        catch (Exception) { session.Dispose(); session = null; }
                    }
                }
            }
            finally
            {
                session?.Dispose();
                turn.Release();
            }
        }
        else
            Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => results[name] = WriteOne(name, (bytes, _) => (Workbook.OpenOds(bytes), null), false));

        var report = new List<string>();
        var counts = new SortedDictionary<string, long>(StringComparer.Ordinal);
        var patterns = new Dictionary<string, (long Count, string Example)>(StringComparer.Ordinal);
        int written = 0, refused = 0, failed = 0, alike = 0, repaired = 0;
        long cells = 0, same = 0;
        foreach (var name in names)
        {
            var result = results[name];
            if (!result.Opened)
                continue;
            if (result.Refused)
            {
                refused++;
                continue;
            }
            if (result.Failed is { } why)
            {
                failed++;
                report.Add($"{name}: failed: {why}");
                continue;
            }
            written++;
            if (result.Repaired != null)
            {
                repaired++;
                report.Add($"{name}: {result.Repaired}");
            }
            cells += result.Cells;
            same += result.Same;
            foreach (var (kind, count) in result.Counts)
                counts[kind] = counts.GetValueOrDefault(kind) + count;
            foreach (var (shape, count) in result.Patterns)
                patterns[shape] = patterns.TryGetValue(shape, out var seen) ? (seen.Count + count.Count, seen.Example) : (count.Count, name + " " + count.Example);
            if (result.Counts.Count == 0)
                alike++;
            else
                report.Add($"{name}: {string.Join(", ", result.Counts.Select(c => $"{c.Key} {c.Value}"))}\n      " + string.Join("\n      ", result.Lines));
        }
        var output = Path.Combine(OdsBooks.Root, excel ? "write-excel.txt" : "write.txt");
        File.WriteAllLines(output, report, System.Text.Encoding.UTF8);
        File.WriteAllLines(Path.ChangeExtension(output, null) + "-patterns.txt", patterns.GroupBy(p => p.Key[..p.Key.IndexOf('\t')])
            .SelectMany(g => g.OrderByDescending(p => p.Value.Count).Take(200).Select(p => $"{p.Value.Count,8} {p.Key}  [{p.Value.Example}]")), System.Text.Encoding.UTF8);
        foreach (var line in report.Take(verbose ? int.MaxValue : 20))
            Console.WriteLine(verbose ? line : line.Split('\n')[0]);
        Console.WriteLine($"ods write{(excel ? " --excel" : "")}: {names.Count} workbooks, {written} written and read back, {alike} alike, {refused} refused (protected with a password), {failed} failed{(excel ? $", {repaired} repaired by Excel" : "")}; "
                          + $"{cells:N0} cells, {same:N0} the same; differences: {string.Join(", ", counts.Select(c => $"{c.Key} {c.Value}"))}; {clock.Elapsed.TotalSeconds:F0} s");
        Console.WriteLine($"  all differences: {output}");
        return failed == 0 ? 0 : 1;
    }

    sealed class Written
    {
        public bool Opened, Refused;
        public string? Failed, Repaired;
        public long Cells, Same;
        public readonly SortedDictionary<string, long> Counts = new(StringComparer.Ordinal);
        public readonly Dictionary<string, (long Count, string Example)> Patterns = new(StringComparer.Ordinal);
        public readonly List<string> Lines = [];

        public void Count(string kind, string where, string wanted, string got, bool single = false)
        {
            Counts[kind] = Counts.GetValueOrDefault(kind) + 1;
            if (Counts[kind] <= 25)
                Lines.Add($"{where} {kind}: wanted {wanted}, got {got}");
            var shape = kind + "\t" + (single ? "" : $"wanted {wanted}, got {got}");
            Patterns[shape] = Patterns.TryGetValue(shape, out var seen) ? (seen.Count + 1, seen.Example) : (1, where);
        }
    }

    static Written WriteOne(string name, Func<byte[], Workbook, (Workbook Book, string? Repaired)> back, bool throughExcel)
    {
        var result = new Written();
        Workbook wanted;
        try
        {
            using var file = new FileStream(File.Exists(name) ? name : Repo.File(name), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            var original = new byte[file.Length];
            file.ReadExactly(original);
            wanted = Workbook.Open(original, File.Exists(name) ? null : Repo.Password(name));
            result.Opened = wanted.Sheets.Count > 0;
        }
        catch (Exception)
        {
            return result;
        }
        byte[] bytes;
        try
        {
            bytes = wanted.ToOds();
        }
        catch (InvalidOperationException e) when (e.Message.Contains("password", StringComparison.Ordinal))
        {
            result.Refused = true;
            return result;
        }
        catch (Exception e)
        {
            result.Failed = $"writing: {e.GetType().Name}: {e.Message.Split('\n')[0]} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}";
            return result;
        }
        try
        {
            var (got, repaired) = back(bytes, wanted);
            result.Repaired = repaired;
            Compare(wanted, got, result, throughExcel);
        }
        catch (Exception e)
        {
            result.Failed = $"reading: {e.GetType().Name}: {e.Message.Split('\n')[0]} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}";
        }
        return result;
    }

    static void Compare(Workbook wanted, Workbook got, Written result, bool throughExcel)
    {
        if (wanted.Sheets.Count != got.Sheets.Count)
            result.Count("sheets", "", string.Join("|", wanted.Sheets.Select(s => s.Name)), string.Join("|", got.Sheets.Select(s => s.Name)), true);
        for (var i = 0; i < Math.Min(wanted.Sheets.Count, got.Sheets.Count); i++)
        {
            var (a, b) = (wanted.Sheets[i], got.Sheets[i]);
            if (a.Name != b.Name && !throughExcel)
                result.Count("sheets", a.Name, a.Name, b.Name, true);
            if (a.Visibility != b.Visibility && (a.Visibility != SheetVisibility.VeryHidden || b.Visibility != SheetVisibility.Hidden))
                result.Count("visibility", a.Name, a.Visibility.ToString(), b.Visibility.ToString());
            if (!a.HasCells || !b.HasCells)
                continue;
            Cells(a, b, result);
            Besides(a, b, result);
        }
        foreach (var name in wanted.Names)
        {
            if (name.IsBuiltIn || name.Hidden)
                continue;
            var other = got.Names.FirstOrDefault(n => n.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase) && n.Sheet?.Index == name.Sheet?.Index);
            if (Plain(other?.Formula) != Plain(name.Formula) && !(other == null && External().IsMatch(name.Formula ?? "")))
                result.Count("names", name.Name, name.Formula ?? "", other == null ? "nothing" : other.Formula ?? "", true);
        }
    }

    static void Cells(Worksheet a, Worksheet b, Written result)
    {
        var count = 0;
        a.Load();
        b.Load();
        var merged = a.MergedRanges;
        for (var r = 0; r < Math.Max(a.Cells.RowCount, b.Cells.RowCount) && count < MaxCells; r++)
        {
            var columns = new SortedSet<int>();
            foreach (var row in new[] { a.Cells.Row(r), b.Cells.Row(r) })
            {
                if (row == null)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                    columns.Add(cell.Column);
            }
            foreach (var c in columns)
            {
                count++;
                result.Cells++;
                // Only a merged range's first cell is looked at.
                var inside = merged.Count > 0 && merged.Any(m => m.Contains(r, c) && (m.Row != r || m.Column != c));
                if (inside)
                {
                    result.Same++;
                    continue;
                }
                var anchor = merged.Count > 0 && merged.Any(m => m.Row == r && m.Column == c);
                var (x, y) = (Look(a, r, c, true), Look(b, r, c, false));
                var alike = true;
                for (var k = 0; k < LookKinds.Length; k++)
                {
                    // Of a merged range without a value its first cell comes back with its borders and its fill alone, as in Excel.
                    if (x[k] == y[k] || k == 4 && x[4] == "mixed" && y[4] != "none" || anchor && (k == 5 || k is 3 or 6 or 7 && x[0] == "empty") || k == 1 && (Carried(x[1], y[1]) || x[1].Length == 0 && b.ArrayRange(r, c) is { } whole && a.ArrayRange(whole.Row, whole.Column) != null))
                        continue;
                    alike = false;
                    if (k == 2)
                        result.Count("shown", $"{a.Name}!{new CellRef(r, c)}", $"{x[2]} by {a.Style(r, c).NumberFormatCode}", $"{y[2]} by {b.Style(r, c).NumberFormatCode}", true);
                    else
                        result.Count(LookKinds[k], $"{a.Name}!{new CellRef(r, c)}", x[k], y[k], k <= 1);
                }
                if (alike)
                    result.Same++;
            }
        }
    }

    /// <summary>
    /// Whether a formula says the same though it reads otherwise: a table's cells come as the cells they are; links to
    /// other files, data tables, functions with parameters of their own and unknown ones leave their value only.
    /// </summary>
    static bool Carried(string wanted, string got)
    {
        if (wanted.Equals(got, StringComparison.OrdinalIgnoreCase))
            return true;
        if (got.Length == 0)
            return External().IsMatch(wanted) || wanted.StartsWith("=TABLE(", StringComparison.Ordinal) || wanted.Contains("_xlpm.", StringComparison.Ordinal);
        return wanted.Contains('[') && !got.Contains('[');
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"\[[0-9]+\]")]
    private static partial System.Text.RegularExpressions.Regex External();

    /// <summary>A name's formula without parentheses about it, a cell as it is written alone.</summary>
    static string? Plain(string? formula)
    {
        if (formula == null)
            return null;
        var text = OneCell().Replace(formula, "$1");
        return text.StartsWith("=(", StringComparison.Ordinal) && text.EndsWith(')') && text.IndexOf(')') == text.Length - 1 ? "=" + text[2..^1] : text;
    }

    /// <summary>A rule as it looks: its colors worked out, without what OpenDocument has no words for (rules that stop, a font's name and size, a bar's border).</summary>
    static string Plain(ConditionalRule rule, Stylesheet styles)
    {
        StyleColor? Rgb(StyleColor? color) => color is { Kind: not ColorKind.Automatic } own && styles.Resolve(own) is { } rgb ? StyleColor.FromRgb(rgb) : null;
        BorderEdge Edge(BorderEdge edge) => edge with { Color = edge.Style == BorderStyle.None ? null : Rgb(edge.Color) };
        var look = rule.Look is not { } l ? null : l with
        {
            FontName = null, FontSize = null, FontScheme = null, FontColor = Rgb(l.FontColor), NumberFormat = l.NumberFormat?.Replace("\"", "", StringComparison.Ordinal).Replace("\\", "", StringComparison.Ordinal),
            Fill = l.Fill == null ? null : CellFill.Solid((Rgb(l.Fill.Foreground) ?? Rgb(l.Fill.Background)).GetValueOrDefault()),
            Border = l.Border is not { } b || new[] { b.Left, b.Right, b.Top, b.Bottom }.All(e => e.Style == BorderStyle.None) ? null
                : b with { Left = Edge(b.Left), Right = Edge(b.Right), Top = Edge(b.Top), Bottom = Edge(b.Bottom) },
        };
        return (rule with
        {
            StopIfTrue = false, Look = look, Colors = [],
            Bar = rule.Bar is not { } bar ? null : bar with { Color = Rgb(bar.Color).GetValueOrDefault(), NegativeColor = Rgb(bar.NegativeColor), AxisColor = Rgb(bar.AxisColor).GetValueOrDefault(), Border = null, NegativeBorder = null },
        }).ToString() + string.Join(' ', rule.Colors.Select(c => $"{c.At} {Rgb(c.Color)}"));
    }

    /// <summary>A cell as it looks: with what its table's style gives it, its colors worked out, what OpenDocument has no words for as what comes nearest.</summary>
    static string[] Look(Worksheet sheet, int r, int c, bool original)
    {
        var value = sheet[r, c];
        var styles = sheet.Workbook.Styles;
        var format = sheet.Style(r, c);
        if (original && !sheet.StyledTables.IsEmpty)
            format = sheet.StyledTables.Apply(r, c, format);
        string Rgb(StyleColor? color, uint usual) => (color is { Kind: not ColorKind.Automatic } own ? styles.Resolve(own) ?? usual : usual).ToString("X6", CultureInfo.InvariantCulture);
        var (font, border, alignment) = (format.Font, format.Border, format.Alignment);
        string Side(BorderEdge edge) => edge.Style == BorderStyle.None ? "-" : (edge.Style switch
        {
            // Hair lines and those of dashes and dots come as what is nearest.
            BorderStyle.Hair => BorderStyle.Dotted,
            BorderStyle.DashDot or BorderStyle.DashDotDot => BorderStyle.Dashed,
            BorderStyle.MediumDashDot or BorderStyle.MediumDashDotDot or BorderStyle.SlantDashDot => BorderStyle.MediumDashed,
            var own => own,
        }) + ":" + Rgb(edge.Color, 0);
        var shown = value.Kind switch
        {
            ValueKind.Number => "n " + value.Number.ToString("G12", CultureInfo.InvariantCulture),
            ValueKind.Text when value.Text.Length == 0 => "empty",
            ValueKind.Text => "s " + Compact(value.Text.ReplaceLineEndings("\n")),
            ValueKind.Logical => "b " + (value.Logical ? "TRUE" : "FALSE"),
            ValueKind.Error => "e " + CellErrors.Text(value.Error),
            _ => "empty",
        };
        var horizontal = alignment.Horizontal switch { HorizontalAlignment.Distributed => HorizontalAlignment.Justify, HorizontalAlignment.CenterContinuous => HorizontalAlignment.Left, var own => own };
        var vertical = alignment.Vertical is VerticalAlignment.Distributed or VerticalAlignment.Justify ? VerticalAlignment.Bottom : alignment.Vertical;
        var fill = original ? OdsFill(styles, format.Fill) : format.Fill.Pattern == FillPattern.None ? "none" : Rgb(format.Fill.Foreground, 0);
        return
        [
            shown,
            sheet.Formula(r, c) ?? "",
            value.Kind == ValueKind.Number ? format.NumberFormat(sheet.Workbook.Culture).Format(value, sheet.Workbook.Culture, sheet.Workbook.Date1904).Text : "",
            $"{font.Name.ToUpperInvariant()} {font.Size.ToString("0.##", CultureInfo.InvariantCulture)}{(font.Bold ? " b" : "")}{(font.Italic ? " i" : "")}{(font.Strike ? " s" : "")}"
            + $"{(font.Underline switch { UnderlineStyle.None => "", UnderlineStyle.Double or UnderlineStyle.DoubleAccounting => " uu", _ => " u" })}{(font.VerticalAlign != FontVerticalAlign.Baseline ? " " + font.VerticalAlign : "")} {Rgb(font.Color, 0)}",
            fill,
            $"{Side(border.Left)} {Side(border.Right)} {Side(border.Top)} {Side(border.Bottom)}{(border.DiagonalUp || border.DiagonalDown ? $" {(border.DiagonalUp ? "up" : "")}{(border.DiagonalDown ? "down" : "")} {Side(border.Diagonal)}" : "")}",
            $"{horizontal} {vertical}{(alignment.WrapText ? " wrap" : "")}{(alignment.ShrinkToFit ? " shrink" : "")}{(alignment.Indent != 0 ? " indent " + alignment.Indent : "")}{(alignment.TextRotation != 0 ? " rotation " + alignment.TextRotation : "")}{(alignment.ReadingOrder != 0 ? " order " + alignment.ReadingOrder : "")}",
            $"{(format.Protection.Locked ? "locked" : "unlocked")}{(format.Protection.Hidden ? " hidden" : "")}",
        ];
    }

    static string OdsFill(Stylesheet styles, CellFill fill) => fill.Pattern switch
    {
        _ when fill.Gradient != null => "mixed",
        FillPattern.None => "none",
        FillPattern.Solid => ((fill.Foreground is { Kind: not ColorKind.Automatic } own ? styles.Resolve(own) : null) ?? 0).ToString("X6", CultureInfo.InvariantCulture),
        _ => "mixed",
    };

    /// <summary>What the sheets say besides their cells.</summary>
    static void Besides(Worksheet a, Worksheet b, Written result)
    {
        void Same(string kind, string where, IEnumerable<string> wanted, IEnumerable<string> got)
        {
            var (x, y) = (wanted.ToList(), got.ToList());
            var (missing, more) = (x.Except(y).ToList(), y.Except(x).ToList());
            if (missing.Count + more.Count > 0)
                result.Count(kind, where, string.Join(" ; ", missing.Take(6)) + (missing.Count > 6 ? $" (+{missing.Count - 6})" : ""), string.Join(" ; ", more.Take(6)) + (more.Count > 6 ? $" (+{more.Count - 6})" : ""), true);
        }
        static string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
        var at = a.Name;
        Same("merged", at, a.MergedRanges.Select(m => m.ToString()), b.MergedRanges.Select(m => m.ToString()));
        Same("links", at, a.Hyperlinks.Where(h => h.Range.IsSingleCell && a[h.Range.Row, h.Range.Column].Kind != ValueKind.Empty).Select(h => $"{h.Range} {h.Address}|{h.Location}|{h.Tip}"), b.Hyperlinks.Select(h => $"{h.Range} {h.Address}|{h.Location}|{h.Tip}"));
        Same("notes", at, a.Notes.Select(n => $"{n.Cell} {n.Author}: {Compact(n.Text.ReplaceLineEndings("\n"))} {n.Visible}"), b.Notes.Select(n => $"{n.Cell} {n.Author}: {Compact(n.Text.ReplaceLineEndings("\n"))} {n.Visible}"));
        Same("validations", at, a.Validations.SelectMany(v => v.Ranges.Select(r => $"{r} {v.Rule}")), b.Validations.SelectMany(v => v.Ranges.Select(r => $"{r} {v.Rule}")));
        Same("conditions", at, a.ConditionalRules.SelectMany(v => v.Ranges.Select(r => $"{r} {Plain(v.Rule, a.Workbook.Styles)}")), b.ConditionalRules.SelectMany(v => v.Ranges.Select(r => $"{r} {Plain(v.Rule, b.Workbook.Styles)}")));
        Same("filter", at, a.AutoFilterRange is { } filter ? [filter.ToString()] : [], b.AutoFilterRange is { } other ? [other.ToString()] : []);
        var last = Math.Min(Grid.Columns - 1, Math.Max(a.UsedRange?.LastColumn ?? 0, b.UsedRange?.LastColumn ?? 0) + 3);
        Same("columns", at, Enumerable.Range(0, last + 1).Select(c => $"{CellRef.ColumnName(c)} {a.OwnPixels(c)}{(a.ColumnPixels(c) == 0 ? " hidden" : "")}"), Enumerable.Range(0, last + 1).Select(c => $"{CellRef.ColumnName(c)} {b.OwnPixels(c)}{(b.ColumnPixels(c) == 0 ? " hidden" : "")}"));
        var rows = Math.Min(2000, Math.Max(a.UsedRange?.LastRow ?? 0, b.UsedRange?.LastRow ?? 0) + 3);
        Same("rows", at, Enumerable.Range(0, rows).Select(r => $"{r + 1} {Number(a.RowHeight(r))}"), Enumerable.Range(0, rows).Select(r => $"{r + 1} {Number(b.RowHeight(r))}"));
        Same("outline", at, Levels(a, rows), Levels(b, rows));
        static string Window(Worksheet s) => $"{s.View.Zoom} grid {s.View.GridLines} frozen {s.FrozenRows},{s.FrozenColumns} right to left {s.View.RightToLeft} at {s.ActiveCell}";
        if (Window(a) != Window(b))
            result.Count("window", at, Window(a), Window(b), true);
        static string Page(Worksheet s) => s.PageSetup is var p ? $"{p.Orientation} {p.Scale} fit {p.Fit} {Number(p.Margins.Left)},{Number(p.Margins.Right)},{Number(p.Margins.Top)},{Number(p.Margins.Bottom)},{Number(p.Margins.Header)},{Number(p.Margins.Footer)} "
            + $"center {p.CenterHorizontally},{p.CenterVertically} grid {p.GridLines} headings {p.Headings} over {p.OverThenDown} first {p.FirstPageNumber}" : "";
        if (Page(a) != Page(b))
            result.Count("page", at, Page(a), Page(b), true);
        static string Headers(Worksheet s) => s.PageSetup is var p ? $"{p.Header} / {p.Footer} / {(p.DifferentFirstPage ? $"{p.FirstHeader} / {p.FirstFooter}" : "")} / {(p.DifferentEvenPages ? $"{p.EvenHeader} / {p.EvenFooter}" : "")}" : "";
        if (Headers(a) != Headers(b))
            result.Count("headers", at, Headers(a), Headers(b), true);
        Same("print", at, [string.Join(",", a.PrintArea), .. a.RowBreaks.Select(x => "row " + x), .. a.ColumnBreaks.Select(x => "column " + x), $"{a.PrintTitleRows} {a.PrintTitleColumns}"],
            [string.Join(",", b.PrintArea), .. b.RowBreaks.Select(x => "row " + x), .. b.ColumnBreaks.Select(x => "column " + x), $"{b.PrintTitleRows} {b.PrintTitleColumns}"]);
        static IEnumerable<string> Objects(Worksheet s) => s.Drawings.Where(d => d.Kind is not (DrawingKind.Group or DrawingKind.Other or DrawingKind.Control or DrawingKind.ActiveX or DrawingKind.Embedded or DrawingKind.Slicer or DrawingKind.Timeline)).Select(d => $"{d.Kind} {Math.Round(d.Left)},{Math.Round(d.Top)} {Math.Round(d.Width)}x{Math.Round(d.Height)}{(d.Chart is { } chart ? $" {chart.Kind} {chart.Series.Count}" : "")}");
        Same("drawings", at, Objects(a), Objects(b));
    }

    static IEnumerable<string> Levels(Worksheet sheet, int rows)
    {
        for (var r = 0; r < rows; r++)
        {
            if (sheet.Cells.Row(r) is { OutlineLevel: > 0 } row)
                yield return $"{r + 1} level {row.OutlineLevel}";
        }
    }
}
