using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// Excel's side of the scripts of `tests/corpus/xlsx/questions/make`: each block is made of a workbook the engine began,
/// saved by Excel, and what the file says is kept beside the script (see <see cref="MakeFacts"/>).
/// </summary>
[SupportedOSPlatform("windows")]
public static class MakeExcel
{
    const int Automatic = -4105, None = -4142;

    public static int Run(List<string> filters, bool redo)
    {
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-make-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var clock = Stopwatch.StartNew();
        var (asked, failed) = (0, 0);
        using var turn = new ExcelTurn();
        turn.WaitOne();
        // Long scripts are asked in several runs, so that others have their turns between them.
        var (most, left, begun) = (int.TryParse(Environment.GetEnvironmentVariable("MAKE_SECONDS"), out var seconds) ? seconds : int.MaxValue, 0, clock.Elapsed);
        ExcelSession? excel = null;
        try
        {
            foreach (var script in MakeCheck.Scripts(filters))
            {
                var blocks = MakeBlock.Read(script);
                var answers = MakeAnswers.Load(script);
                var version = "";
                try
                {
                    foreach (var block in blocks)
                    {
                        if (block.EngineOnly || !redo && answers.TryGetValue(block.Name, out var known) && known.Hash == block.Hash)
                            continue;
                        if ((clock.Elapsed - begun).TotalSeconds > most)
                        {
                            left++;
                            continue;
                        }
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
                        version = "Excel " + excel.Version;
                        try
                        {
                            answers[block.Name] = new MakeAnswers.Answer(block.Hash, excel.Step(() => Ask(excel, block, folder)));
                            asked++;
                        }
                        // Out of memory is a number Excel gives as others (a text file of one character), not a state of this program.
                        catch (Exception e) when (e is COMException or OutOfMemoryException or IOException or InvalidOperationException or FormatException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or ArgumentException)
                        {
                            failed++;
                            Console.WriteLine($"  {Path.GetFileName(script)}: {block.Name}: {e.Message}");
                            if (excel.Broken)
                                excel = null;
                            else
                                excel.CloseAll();
                        }
                    }
                }
                finally
                {
                    // What was answered stays, whatever stopped the rest.
                    if (version.Length > 0)
                        MakeAnswers.Save(script, blocks, answers, version);
                }
            }
        }
        finally
        {
            excel?.Dispose();
            turn.Release();
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"make: {asked} blocks asked, {failed} failed{(left > 0 ? $", {left} left" : "")}; {clock.Elapsed.TotalSeconds:F0} s");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// What Excel makes of the engine's workbooks: each block's file is opened by Excel and saved again, and has to say
    /// the same after it. Markup Excel does not take is refused at opening, or gone after saving.
    /// </summary>
    public static int Reopen(List<string> filters, bool verbose)
    {
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-made-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var clock = Stopwatch.StartNew();
        var results = new SortedDictionary<string, string>(StringComparer.Ordinal);
        using var turn = new ExcelTurn();
        turn.WaitOne();
        var (most, begun) = (int.TryParse(Environment.GetEnvironmentVariable("MAKE_SECONDS"), out var seconds) ? seconds : int.MaxValue, clock.Elapsed);
        ExcelSession? excel = null;
        try
        {
            foreach (var script in MakeCheck.Scripts(filters))
            {
                foreach (var block in MakeBlock.Read(script))
                {
                    var name = $"{Path.GetFileNameWithoutExtension(script)}/{block.Name}";
                    if ((clock.Elapsed - begun).TotalSeconds > most)
                    {
                        // Others have their turns between the portions of a long run.
                        excel?.Dispose();
                        excel = null;
                        turn.Release();
                        turn.WaitOne();
                        begun = clock.Elapsed;
                    }
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
                    try
                    {
                        var (facts, file) = MakeEngine.Make(block);
                        var kept = excel.Step(() => Again(excel, file, folder, block.FitsRows));
                        kept.RemoveAll(OfSession);
                        var mine = facts.Where(f => !f.StartsWith("refused ", StringComparison.Ordinal) && !OfSession(f)).ToList();
                        results[name] = MakeCheck.Compare(name, MakeCheck.Compared(kept, block), MakeCheck.Compared(mine, block), verbose);
                    }
                    catch (Exception e) when (e is COMException or IOException or InvalidOperationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                    {
                        results[name] = "failed: " + e.Message;
                        Console.WriteLine($"{name}: {results[name]}");
                        if (excel.Broken)
                            excel = null;
                        else
                            excel.CloseAll();
                    }
                }
            }
        }
        finally
        {
            excel?.Dispose();
            turn.Release();
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"reopened: {results.Values.Count(r => r == "ok")} the same after Excel saved them, {results.Values.Count(r => r != "ok")} otherwise; {clock.Elapsed.TotalSeconds:F0} s");
        Checks.Baseline.Update("reopened", results);
        return 0;
    }

    /// <summary>
    /// What a file opened and saved says of this Excel: it calculates by hand and not before saving, and marks the sheets of other
    /// workbooks the file keeps no values of.
    /// </summary>
    static bool OfSession(string fact) =>
        fact is "calcPr calcCompleted=0" or "calcPr calcOnSave=0" or "calcPr calcMode=manual" || fact.StartsWith("link ", StringComparison.Ordinal) && fact.Contains(" misses ", StringComparison.Ordinal);

    static List<string> Again(ExcelSession excel, byte[] file, string folder, bool heights)
    {
        var path = Path.Combine(folder, "Made.xlsx");
        var saved = Path.Combine(folder, "Saved.xlsx");
        File.WriteAllBytes(path, file);
        if (File.Exists(saved))
            File.Delete(saved);
        dynamic book = excel.Open(path);
        try
        {
            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    book.SaveAs(Filename: saved, FileFormat: 51, AddToMru: false);
                    break;
                }
                catch (COMException e) when (e.HResult == unchecked((int)0x800AC472) && attempt < 50)
                {
                    // Excel still refreshes what the file asks for on opening, and takes no orders meanwhile.
                    Thread.Sleep(200);
                }
            }
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return MakeFacts.Read(File.ReadAllBytes(saved), heights);
    }

    static List<string> Ask(ExcelSession excel, MakeBlock block, string folder)
    {
        var path = Path.Combine(folder, "Book.xlsx");
        var saved = Path.Combine(folder, "Saved.xlsx");
        File.WriteAllBytes(path, block.Base());
        dynamic book = excel.Open(path);
        var refused = new List<string>();
        try
        {
            dynamic sheet = book.Worksheets[1];
            foreach (var line in block.Lines)
            {
                try
                {
                    if (line.Op == "sheet")
                        sheet = book.Worksheets[line[0]];
                    else
                        Apply(excel.Application, book, sheet, line);
                }
                catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException { InnerException: COMException } && !ExcelSession.IsBusy(e))
                {
                    refused.Add("refused " + line.Source);
                    if (Environment.GetEnvironmentVariable("MAKE_VERBOSE") != null)
                        Console.WriteLine($"    {block.Name}: {line.Source}: {(e.InnerException ?? e).Message}");
                }
            }
            if (File.Exists(saved))
                File.Delete(saved);
            book.SaveAs(Filename: saved, FileFormat: 51, AddToMru: false);
        }
        finally
        {
            ExcelSession.Close(book);
        }
        var facts = MakeFacts.Read(File.ReadAllBytes(saved), block.FitsRows);
        // Words that ask for a workbook's calculation tell this Excel how to calculate first; the files of all others say how it was told to for the checks.
        if (!(bool)excel.Application.CalculateBeforeSave && !block.Lines.Exists(l => l.Op == "book"))
            facts.RemoveAll(OfSession);
        // A folder to keep what Excel made, to look at its markup.
        if (Environment.GetEnvironmentVariable("MAKE_KEEP") is { Length: > 0 } keep)
            File.Copy(saved, Path.Combine(Directory.CreateDirectory(keep).FullName, block.Name.Replace(':', ' ') + ".xlsx"), true);
        File.Delete(saved);
        // Of a block that sets nothing of calculation or links the file says there only what this session does.
        if (!block.Lines.Exists(l => l.Op is "book" or "put" or "other" or "refer" or "refer-name"))
            facts.RemoveAll(OfSession);
        return [.. refused, .. facts];
    }

    public static int Bgr(string color)
    {
        var rgb = uint.Parse(color.AsSpan(1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
        return (int)((rgb >> 16 & 0xFF) | (rgb & 0xFF00) | (rgb & 0xFF) << 16);
    }

    /// <summary>Gives a font, a fill's color or a line a color: #RRGGBB, theme:4:0.4, index:5 or auto.</summary>
    internal static void Color(dynamic target, string color)
    {
        if (color[0] == '#')
            target.Color = Bgr(color);
        else if (color.StartsWith("theme:", StringComparison.Ordinal))
        {
            var parts = color.Split(':');
            target.ThemeColor = int.Parse(parts[1], CultureInfo.InvariantCulture) + 1;
            if (parts.Length > 2)
                target.TintAndShade = double.Parse(parts[2], CultureInfo.InvariantCulture);
        }
        else if (color.StartsWith("index:", StringComparison.Ordinal))
            target.ColorIndex = int.Parse(color.AsSpan(6), CultureInfo.InvariantCulture);
        else
            target.ColorIndex = Automatic;
    }

    static void PatternColor(dynamic interior, string color)
    {
        if (color[0] == '#')
            interior.PatternColor = Bgr(color);
        else if (color.StartsWith("theme:", StringComparison.Ordinal))
        {
            var parts = color.Split(':');
            interior.PatternThemeColor = int.Parse(parts[1], CultureInfo.InvariantCulture) + 1;
            if (parts.Length > 2)
                interior.PatternTintAndShade = double.Parse(parts[2], CultureInfo.InvariantCulture);
        }
        else
            interior.PatternColorIndex = Automatic;
    }

    /// <summary>The kinds of charts by the names the engine gives them (FreeSlate.Xlsx.ChartKind), as Excel's object model numbers them.</summary>
    static readonly Dictionary<string, int> ChartKinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Column"] = 51, ["ColumnStacked"] = 52, ["ColumnPercent"] = 53, ["Column3D"] = 54, ["Column3DStacked"] = 55, ["Column3DPercent"] = 56, ["Column3DDeep"] = -4100,
        ["Bar"] = 57, ["BarStacked"] = 58, ["BarPercent"] = 59, ["Bar3D"] = 60, ["Bar3DStacked"] = 61, ["Bar3DPercent"] = 62,
        ["Line"] = 4, ["LineStacked"] = 63, ["LinePercent"] = 64, ["LineMarkers"] = 65, ["LineMarkersStacked"] = 66, ["LineMarkersPercent"] = 67, ["Line3D"] = -4101,
        ["Area"] = 1, ["AreaStacked"] = 76, ["AreaPercent"] = 77, ["Area3D"] = -4098, ["Area3DStacked"] = 78, ["Area3DPercent"] = 79,
        ["Pie"] = 5, ["PieExploded"] = 69, ["Pie3D"] = -4102, ["Pie3DExploded"] = 70, ["PieOfPie"] = 68, ["BarOfPie"] = 71, ["Doughnut"] = -4120, ["DoughnutExploded"] = 80,
        ["Scatter"] = -4169, ["ScatterSmooth"] = 73, ["ScatterSmoothMarkers"] = 72, ["ScatterLines"] = 75, ["ScatterLinesMarkers"] = 74, ["Bubble"] = 15, ["Bubble3D"] = 87,
        ["Radar"] = -4151, ["RadarMarkers"] = 81, ["RadarFilled"] = 82, ["StockHighLowClose"] = 88, ["StockOpenHighLowClose"] = 89, ["StockVolumeHighLowClose"] = 90, ["StockVolumeOpenHighLowClose"] = 91,
        ["Surface"] = 83, ["SurfaceWireframe"] = 84, ["Contour"] = 85, ["ContourWireframe"] = 86,
        ["Treemap"] = 117, ["Histogram"] = 118, ["Waterfall"] = 119, ["Sunburst"] = 120, ["BoxWhisker"] = 121, ["Pareto"] = 122, ["Funnel"] = 123, ["RegionMap"] = 140,
    };

    internal static readonly Dictionary<string, (int Line, int Weight)> Lines = new()
    {
        ["thin"] = (1, 2), ["medium"] = (1, -4138), ["thick"] = (1, 4), ["hair"] = (1, 1), ["dashed"] = (-4115, 2), ["dotted"] = (-4118, 2), ["double"] = (-4119, 4),
        ["mediumDashed"] = (-4115, -4138), ["dashDot"] = (4, 2), ["mediumDashDot"] = (4, -4138), ["dashDotDot"] = (5, 2), ["mediumDashDotDot"] = (5, -4138), ["slantDashDot"] = (13, -4138),
        ["none"] = (None, 0),
    };

    static readonly Dictionary<string, int> Patterns = new()
    {
        ["none"] = None, ["solid"] = 1, ["gray125"] = 17, ["lightGray"] = -4124, ["mediumGray"] = -4125, ["darkGray"] = -4126, ["gray0625"] = 18, ["darkHorizontal"] = -4128, ["darkVertical"] = -4166,
        ["darkDown"] = -4121, ["darkUp"] = -4162, ["darkGrid"] = 9, ["darkTrellis"] = 10, ["lightHorizontal"] = 11, ["lightVertical"] = 12, ["lightDown"] = 13, ["lightUp"] = 14, ["lightGrid"] = 15, ["lightTrellis"] = 16,
    };

    static readonly Dictionary<string, int> Horizontal = new()
    {
        ["general"] = 1, ["left"] = -4131, ["center"] = -4108, ["right"] = -4152, ["fill"] = 5, ["justify"] = -4130, ["across"] = 7, ["distributed"] = -4117,
    };

    static readonly Dictionary<string, int> Vertical = new() { ["top"] = -4160, ["center"] = -4108, ["bottom"] = -4107, ["justify"] = -4130, ["distributed"] = -4117 };

    static readonly Dictionary<string, int> Underlines = new() { ["none"] = None, ["single"] = 2, ["double"] = -4119, ["singleAccounting"] = 4, ["doubleAccounting"] = 5 };

    static readonly Dictionary<string, int[]> Sides = new()
    {
        ["left"] = [7], ["top"] = [8], ["bottom"] = [9], ["right"] = [10], ["inside-v"] = [11], ["inside-h"] = [12], ["down"] = [5], ["up"] = [6],
        ["outline"] = [7, 8, 9, 10], ["inside"] = [11, 12], ["all"] = [7, 8, 9, 10, 11, 12],
    };

    static readonly Dictionary<string, int> Operators = new()
    {
        ["between"] = 1, ["notBetween"] = 2, ["equal"] = 3, ["notEqual"] = 4, ["greaterThan"] = 5, ["lessThan"] = 6, ["greaterThanOrEqual"] = 7, ["lessThanOrEqual"] = 8,
    };

    /// <summary>The look of cells, of a named style or of a conditional format: font, fill, number format, alignment, protection, all the same words.</summary>
    internal static void Look(dynamic target, MakeLine line, bool condition = false)
    {
        dynamic font = target.Font;
        if (line.Get("font") is { } name)
            font.Name = name;
        if (line.Number_("size") is { } size)
            font.Size = size;
        if (line.Flag("bold") is { } bold)
            font.Bold = bold;
        if (line.Flag("italic") is { } italic)
            font.Italic = italic;
        if (line.Flag("strike") is { } strike)
            font.Strikethrough = strike;
        if (line.Get("underline") is { } underline)
            font.Underline = Underlines[underline];
        if (line.Get("script") is { } script)
        {
            if (script == "super")
                font.Superscript = true;
            else if (script == "sub")
                font.Subscript = true;
            else
                (font.Superscript, font.Subscript) = (false, false);
        }
        if (line.Get("color") is { } color)
            Color(font, color);
        if (line.Get("number") is { } number)
            ExcelSession.Set((object)target, "NumberFormat", number);
        dynamic interior = target.Interior;
        if (line.Get("pattern") is { } pattern)
            interior.Pattern = Patterns[pattern];
        if (line.Get("fill") is { } fill)
        {
            if (fill == "none")
                interior.Pattern = None;
            else
                Color(interior, fill);
        }
        if (line.Get("ink") is { } ink)
            PatternColor(interior, ink);
        if (condition)
            return;
        if (line.Get("h") is { } h)
            target.HorizontalAlignment = Horizontal[h];
        if (line.Get("v") is { } v)
            target.VerticalAlignment = Vertical[v];
        if (line.Flag("wrap") is { } wrap)
            target.WrapText = wrap;
        if (line.Flag("shrink") is { } shrink)
            target.ShrinkToFit = shrink;
        if (line.Number_("indent") is { } indent)
            target.IndentLevel = (int)indent;
        if (line.Get("rotation") is { } rotation)
            target.Orientation = rotation == "stacked" ? -4166 : int.Parse(rotation, CultureInfo.InvariantCulture);
        if (line.Get("order") is { } order)
            target.ReadingOrder = order switch { "ltr" => -5003, "rtl" => -5004, _ => -5002 };
        if (line.Flag("last") is { } last)
            target.AddIndent = last;
        if (line.Flag("locked") is { } locked)
            target.Locked = locked;
        if (line.Flag("hidden") is { } hidden)
            target.FormulaHidden = hidden;
    }

    static void Line(dynamic border, string style, string? color)
    {
        if (style == "none")
        {
            border.LineStyle = None;
            return;
        }
        var (line, weight) = Lines[style];
        border.LineStyle = line;
        if (line != -4119)
            border.Weight = weight;
        if (color != null)
            Color(border, color);
    }

    /// <summary>A formula in the language of the user's Excel, which validations and conditional formats take: Excel says it of a cell that is emptied again.</summary>
    static object Local(dynamic sheet, string text, bool quoted)
    {
        if (!text.StartsWith('='))
        {
            // A number in the notation of the user's Excel, or a text.
            return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && !quoted ? number.ToString(CultureInfo.CurrentCulture) : text;
        }
        dynamic cell = sheet.Range["XFD1048576"];
        cell.Formula = text;
        var local = (string)cell.FormulaLocal;
        cell.Clear();
        return local;
    }

    internal static void Apply(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic Range(int word = 0)
        {
            // Several areas are put together: their list is written in the user's language.
            dynamic? all = null;
            foreach (var area in line[word].Split(','))
                all = all == null ? sheet.Range[area] : app.Union(all, sheet.Range[area]);
            return all!;
        }
        dynamic Window()
        {
            book.Activate();
            sheet.Activate();
            return app.ActiveWindow;
        }
        switch (line.Op)
        {
            case "set":
                {
                    dynamic cell = Range();
                    var text = line[1];
                    if (line.Quoted.Contains(1) || text.StartsWith('='))
                    {
                        if (text.StartsWith('='))
                            cell.Formula2 = text;
                        else
                            cell.Value2 = text;
                    }
                    else if (text is "TRUE" or "FALSE")
                        cell.Value2 = text == "TRUE";
                    else
                        cell.Value2 = double.Parse(text, CultureInfo.InvariantCulture);
                    break;
                }
            case "format":
                Look(Range(), line);
                break;
            case "clear-formats":
                Range().ClearFormats();
                break;
            case "gradient":
                {
                    dynamic interior = Range().Interior;
                    interior.Pattern = line.Has("path") ? 4001 : 4000;
                    dynamic gradient = interior.Gradient;
                    if (line.Number_("degree") is { } degree)
                        gradient.Degree = degree;
                    if (line.Get("path") is { } path)
                    {
                        var edges = path.Split(',').Select(p => double.Parse(p, CultureInfo.InvariantCulture)).ToArray();
                        (gradient.RectangleLeft, gradient.RectangleRight, gradient.RectangleTop, gradient.RectangleBottom) = (edges[0], edges[1], edges[2], edges[3]);
                    }
                    gradient.ColorStops.Clear();
                    foreach (var stop in line.Words.Skip(1))
                    {
                        var cut = stop.IndexOf(':');
                        dynamic added = gradient.ColorStops.Add(double.Parse(stop.AsSpan(0, cut), CultureInfo.InvariantCulture));
                        Color(added, stop[(cut + 1)..]);
                    }
                    break;
                }
            case "border":
                foreach (var side in Sides[line[1]])
                {
                    // A range of one row or column has no lines inside.
                    if (side == 11 && (int)Range().Columns.Count == 1 || side == 12 && (int)Range().Rows.Count == 1)
                        continue;
                    Line(Range().Borders[side], line[2], line.Get("color"));
                }
                break;
            case "style":
                Range().Style = Style(book, line[1]);
                break;
            case "add-style":
                {
                    dynamic style = line.Get("from") is { } from ? book.Styles.Add(line[0], Range(1)) : book.Styles.Add(line[0]);
                    Look(style, line);
                    break;
                }
            case "change-style":
                Look(Style(book, line[0]), line);
                break;
            case "theme-color":
                // The scheme lists dark 1, light 1, dark 2, light 2 first.
                book.Theme.ThemeColorScheme.Colors(new[] { 2, 1, 4, 3, 5, 6, 7, 8, 9, 10, 11, 12 }[int.Parse(line[0], CultureInfo.InvariantCulture)]).RGB = Bgr(line[1]);
                break;
            case "theme-fonts":
                book.Theme.ThemeFontScheme.MajorFont(1).Name = line[0];
                book.Theme.ThemeFontScheme.MinorFont(1).Name = line[1];
                break;
            case "properties":
                foreach (var (word, name) in new[] { ("title", "Title"), ("subject", "Subject"), ("keywords", "Keywords"), ("comments", "Comments"), ("category", "Category"), ("status", "Content Status"), ("company", "Company"), ("manager", "Manager") })
                {
                    if (line.Get(word) is { } value)
                        book.BuiltinDocumentProperties.Item(name).Value = value;
                }
                break;
            case "property":
                {
                    dynamic properties = book.CustomDocumentProperties;
                    dynamic? there = null;
                    foreach (dynamic property in properties)
                    {
                        if ((string)property.Name == line[0])
                            there = property;
                    }
                    if (there != null)
                        there.Delete();
                    // MsoDocProperties: 1 a whole number, 2 true or false, 4 a text, 5 a number.
                    if (line.Words.Count > 1)
                    {
                        var (kind, value) = line[1] switch
                        {
                            "true" => (2, (object)true), "false" => (2, false),
                            var text when int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var whole) => (1, whole),
                            var text when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) => (5, number),
                            var text => (4, text),
                        };
                        properties.Add(line[0], false, kind, value);
                    }
                    break;
                }
            case "delete-style":
                Style(book, line[0]).Delete();
                break;
            case "width":
                {
                    dynamic columns = Range();
                    if (line[1] == "default")
                        columns.UseStandardWidth = true;
                    else if (line[1] == "auto")
                        columns.EntireColumn.AutoFit();
                    else
                        columns.ColumnWidth = double.Parse(line[1], CultureInfo.InvariantCulture);
                    break;
                }
            case "height":
                {
                    dynamic rows = Range();
                    if (line[1] == "default")
                        rows.UseStandardHeight = true;
                    else if (line[1] == "auto")
                        rows.EntireRow.AutoFit();
                    else
                        rows.RowHeight = double.Parse(line[1], CultureInfo.InvariantCulture);
                    break;
                }
            case "standard-width":
                sheet.StandardWidth = double.Parse(line[0], CultureInfo.InvariantCulture);
                break;
            case "hide" or "unhide":
                {
                    dynamic lines = Range();
                    if (char.IsDigit(line[0][0]))
                        lines.EntireRow.Hidden = line.Op == "hide";
                    else
                        lines.EntireColumn.Hidden = line.Op == "hide";
                    break;
                }
            case "group" or "ungroup":
                {
                    dynamic lines = Range();
                    dynamic whole = char.IsDigit(line[0][0]) ? lines.EntireRow : lines.EntireColumn;
                    if (line.Op == "group")
                        whole.Group();
                    else
                        whole.Ungroup();
                    break;
                }
            case "outline-levels":
                sheet.Outline.ShowLevels(RowLevels: int.Parse(line[0], CultureInfo.InvariantCulture), ColumnLevels: int.Parse(line[1], CultureInfo.InvariantCulture));
                break;
            case "details":
                Range().ShowDetail = line[1] == "show";
                break;
            case "clear-outline":
                Range().ClearOutline();
                break;
            case "summary":
                if (line.Get("rows") is { } rowsAt)
                    sheet.Outline.SummaryRow = rowsAt == "above" ? 0 : 1;
                if (line.Get("columns") is { } columnsAt)
                    sheet.Outline.SummaryColumn = columnsAt == "left" ? -4131 : -4152;
                break;
            case "merge":
                Range().Merge(line.Words.Count > 1 && line[1] == "across");
                break;
            case "unmerge":
                Range().UnMerge();
                break;
            case "link":
                {
                    var arguments = new List<(string, object)> { ("Anchor", (object)Range()), ("Address", line.Get("url") ?? "") };
                    if (line.Get("place") is { } place)
                        arguments.Add(("SubAddress", place));
                    if (line.Get("tip") is { } tip)
                        arguments.Add(("ScreenTip", tip));
                    if (line.Get("text") is { } text)
                        arguments.Add(("TextToDisplay", text));
                    ExcelSession.Call((object)sheet.Hyperlinks, "Add", [.. arguments]);
                    break;
                }
            case "unlink":
                Range().Hyperlinks.Delete();
                break;
            case "clear-links":
                Range().ClearHyperlinks();
                break;
            case "note":
                {
                    dynamic note = Range().AddComment(line[1]);
                    if (line.Flag("visible") is { } visible)
                        note.Visible = visible;
                    if (line.Number_("width") is { } width)
                        note.Shape.Width = width;
                    if (line.Number_("height") is { } height)
                        note.Shape.Height = height;
                    break;
                }
            case "change-note":
                Range().Comment.Text(line[1]);
                break;
            case "show-note":
                Range().Comment.Visible = line[1] == "1";
                break;
            case "delete-note":
                Range().ClearComments();
                break;
            case "validate":
                Validate(book, sheet, line);
                break;
            case "unvalidate":
                Range().Validation.Delete();
                break;
            case "condition":
                Condition(app, sheet, line);
                break;
            case "clear-conditions":
                Range().FormatConditions.Delete();
                break;
            case "name":
                ExcelSession.Call((object)book.Names, "Add", [("Name", line[0]), ("RefersTo", line[1]), ("Visible", line.Flag("visible") ?? true)]);
                break;
            case "local-name":
                ExcelSession.Call((object)sheet.Names, "Add", [("Name", line[0]), ("RefersTo", line[1])]);
                break;
            case "delete-name":
                book.Names.Item(line[0]).Delete();
                break;
            case "data":
                {
                    // A block of values from a cell on: a word for each row, its cells apart by |, numbers as they read, the rest text.
                    dynamic first = sheet.Range[line[0]];
                    for (var r = 1; r < line.Words.Count; r++)
                    {
                        var cells = line[r].Split('|');
                        for (var c = 0; c < cells.Length; c++)
                        {
                            if (cells[c].Length > 0)
                                first.Offset[r - 1, c].Value2 = double.TryParse(cells[c], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? (object)number : cells[c];
                        }
                    }
                    break;
                }
            case "chart":
                {
                    dynamic place = sheet.Range[line.Get("at") ?? "F2:M17"];
                    // As the ribbon does it: the selected cells give the data, and the chart gets a title, and a legend for several series.
                    sheet.Activate();
                    dynamic data = DrawingsExcel.Areas(app, sheet, line[1]);
                    data.Select();
                    dynamic shape = sheet.Shapes.AddChart2(-1, ChartKinds[line[0]], (double)place.Left, (double)place.Top, (double)place.Width, (double)place.Height, true);
                    if (line.Get("by") is { } by)
                        shape.Chart.SetSourceData(data, by == "rows" ? 1 : 2);
                    sheet.Range["A1"].Select();
                    if (line.Get("name") is { } named)
                        shape.Name = named;
                    break;
                }
            case "select":
                Window();
                Range().Select();
                break;
            case "activate":
                sheet.Activate();
                break;
            case "view":
                View(Window(), sheet, line);
                break;
            case "tab":
                if (line[0] == "none")
                    sheet.Tab.ColorIndex = None;
                else
                    Color(sheet.Tab, line[0]);
                break;
            case "visible":
                sheet.Visible = line[0] switch { "hidden" => 0, "very" => 2, _ => -1 };
                break;
            case "page":
                Page(app, sheet, line);
                break;
            case "print-area":
                sheet.PageSetup.PrintArea = line[0] == "none" ? "" : line[0];
                break;
            case "print-titles":
                if (line.Get("rows") is { } titleRows)
                    sheet.PageSetup.PrintTitleRows = titleRows == "none" ? "" : titleRows;
                if (line.Get("columns") is { } titleColumns)
                    sheet.PageSetup.PrintTitleColumns = titleColumns == "none" ? "" : titleColumns;
                break;
            case "sparks":
                Sparks(Range().SparklineGroups.Add(line[1] switch { "line" => 1, "column" => 2, _ => 3 }, line[2]), line);
                break;
            case "change-sparks":
                Sparks(Range().SparklineGroups.Item[1], line);
                break;
            case "spark-data":
                Range().SparklineGroups.Item[1].Item[Place(Range(), line[0])].ModifySourceData(line[1]);
                break;
            case "spark-place":
                Range().SparklineGroups.Item[1].Item[Place(Range(), line[0])].ModifyLocation(sheet.Range[line[1]]);
                break;
            case "group-sparks":
                Range().SparklineGroups.Group(line.Words.Count > 1 ? sheet.Range[line[1]] : Range().Cells[1, 1]);
                break;
            case "ungroup-sparks":
                Range().SparklineGroups.Ungroup();
                break;
            case "unspark":
                Range().SparklineGroups.Clear();
                break;
            case "unspark-groups":
                Range().SparklineGroups.ClearGroups();
                break;
            case "break":
                if (line[0] == "row")
                    sheet.HPageBreaks.Add(Before: sheet.Range[line[1]]);
                else
                    sheet.VPageBreaks.Add(Before: sheet.Range[line[1]]);
                break;
            case "clear-breaks":
                sheet.ResetAllPageBreaks();
                break;
            case "protect":
                {
                    var arguments = new List<(string, object)>();
                    if (line.Get("password") is { } password)
                        arguments.Add(("Password", password));
                    foreach (var (key, name) in new[]
                    {
                        ("objects", "DrawingObjects"), ("contents", "Contents"), ("scenarios", "Scenarios"), ("format-cells", "AllowFormattingCells"), ("format-columns", "AllowFormattingColumns"),
                        ("format-rows", "AllowFormattingRows"), ("insert-columns", "AllowInsertingColumns"), ("insert-rows", "AllowInsertingRows"), ("insert-links", "AllowInsertingHyperlinks"),
                        ("delete-columns", "AllowDeletingColumns"), ("delete-rows", "AllowDeletingRows"), ("sort", "AllowSorting"), ("filter", "AllowFiltering"), ("pivot", "AllowUsingPivotTables"),
                    })
                    {
                        if (line.Flag(key) is { } value)
                            arguments.Add((name, value));
                    }
                    if (line.Get("select") is { } select)
                        sheet.EnableSelection = select switch { "none" => None, "unlocked" => 1, _ => 0 };
                    ExcelSession.Call((object)sheet, "Protect", [.. arguments]);
                    break;
                }
            case "unprotect":
                sheet.Unprotect(line.Get("password") ?? "");
                break;
            case "protect-book":
                {
                    var arguments = new List<(string, object)> { ("Structure", line.Flag("structure") ?? true), ("Windows", line.Flag("windows") ?? false) };
                    if (line.Get("password") is { } password)
                        arguments.Add(("Password", password));
                    ExcelSession.Call((object)book, "Protect", [.. arguments]);
                    break;
                }
            case "unprotect-book":
                book.Unprotect(line.Get("password") ?? "");
                break;
            default:
                if (DrawingsExcel.Apply(app, sheet, line, Path.GetTempPath(), new Func<string, int>(kind => ChartKinds[kind])))
                    break;
                foreach (var words in Extensions.WordsOf(line))
                {
                    if ((bool)words.Excel(app, book, sheet, line))
                        return;
                }
                throw new FormatException($"Line {line.Number}: '{line.Op}' is no operation.");
        }
    }

    /// <summary>A named style by the name files give it: a German Excel calls "Heading 1" by another name, to a program too.</summary>
    static dynamic Style(dynamic book, string name) => book.Styles[German.GetValueOrDefault(name) ?? name];

    static readonly Dictionary<string, string> German = Names();

    static Dictionary<string, string> Names()
    {
        if (CultureInfo.CurrentCulture.TwoLetterISOLanguageName != "de")
            return [];
        var names = new Dictionary<string, string>
        {
            ["Normal"] = "Standard", ["Percent"] = "Prozent", ["Currency"] = "W\u00E4hrung", ["Currency [0]"] = "W\u00E4hrung [0]", ["Comma"] = "Komma", ["Comma [0]"] = "Dezimal [0]",
            ["Good"] = "Gut", ["Bad"] = "Schlecht", ["Neutral"] = "Neutral", ["Calculation"] = "Berechnung", ["Check Cell"] = "Zelle \u00FCberpr\u00FCfen", ["Explanatory Text"] = "Erkl\u00E4render Text",
            ["Input"] = "Eingabe", ["Linked Cell"] = "Verkn\u00FCpfte Zelle", ["Note"] = "Notiz", ["Output"] = "Ausgabe", ["Warning Text"] = "Warnender Text", ["Title"] = "\u00DCberschrift", ["Total"] = "Ergebnis",
        };
        for (var i = 1; i <= 4; i++)
            names[$"Heading {i}"] = $"\u00DCberschrift {i}";
        for (var i = 1; i <= 6; i++)
        {
            names[$"Accent{i}"] = $"Akzent{i}";
            foreach (var share in new[] { 20, 40, 60 })
                names[$"{share}% - Accent{i}"] = $"{share} % - Akzent{i}";
        }
        return names;
    }

    /// <summary>A sparkline's number in the group of a cell, counted from one.</summary>
    static int Place(dynamic cell, string at)
    {
        var group = cell.SparklineGroups.Item[1];
        for (var i = 1; i <= (int)group.Count; i++)
        {
            if ((string)group.Item[i].Location.Address[false, false] == at)
                return i;
        }
        throw new FormatException($"{at} has no sparkline.");
    }

    static void Sparks(dynamic group, MakeLine line)
    {
        if (line.Get("type") is { } type)
            group.Type = type switch { "line" => 1, "column" => 2, _ => 3 };
        if (line.Number_("weight") is { } weight)
            group.LineWeight = weight;
        if (line.Get("color") is { } color)
            Color(group.SeriesColor, color);
        if (line.Get("blanks") is { } blanks)
            group.DisplayBlanksAs = blanks switch { "gap" => 1, "zero" => 2, _ => 3 };
        if (line.Flag("hidden") is { } hidden)
            group.DisplayHidden = hidden;
        if (line.Get("dates") is { } dates)
            group.DateRange = dates;
        dynamic points = group.Points, axes = group.Axes;
        void Point(dynamic point, string name)
        {
            if (line.Flag(name) is { } shown)
                point.Visible = shown;
            if (line.Get(name.TrimEnd('s') + "color") is { } its)
                Color(point.Color, its);
        }
        Point(points.Markers, "markers");
        Point(points.Highpoint, "high");
        Point(points.Lowpoint, "low");
        Point(points.Firstpoint, "first");
        Point(points.Lastpoint, "last");
        Point(points.Negative, "negative");
        if (line.Flag("axis") is { } axis)
            axes.Horizontal.Axis.Visible = axis;
        if (line.Get("axiscolor") is { } axisColor)
            Color(axes.Horizontal.Axis.Color, axisColor);
        if (line.Flag("rtl") is { } reversed)
            axes.Horizontal.RightToLeftPlotOrder = reversed;
        if (line.Get("min") is { } min)
        {
            axes.Vertical.MinScaleType = min switch { "group" => 1, "own" => 2, _ => 3 };
            if (min is not ("group" or "own"))
                axes.Vertical.CustomMinScaleValue = double.Parse(min, CultureInfo.InvariantCulture);
        }
        if (line.Get("max") is { } max)
        {
            axes.Vertical.MaxScaleType = max switch { "group" => 1, "own" => 2, _ => 3 };
            if (max is not ("group" or "own"))
                axes.Vertical.CustomMaxScaleValue = double.Parse(max, CultureInfo.InvariantCulture);
        }
    }

    static void Validate(dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic range = sheet.Range[line[0]];
        sheet.Activate();
        range.Select();
        dynamic validation = range.Validation;
        validation.Delete();
        var kind = line[1] switch { "any" => 0, "whole" => 1, "decimal" => 2, "list" => 3, "date" => 4, "time" => 5, "textLength" => 6, _ => 7 };
        var first = kind is 0 or 3 or 7 ? 2 : 3;
        var arguments = new List<(string, object)> { ("Type", kind), ("AlertStyle", line.Get("style") switch { "warning" => 2, "information" => 3, _ => 1 }) };
        if (first == 3)
            arguments.Add(("Operator", Operators[line[2]]));
        if (line.Words.Count > first)
        {
            var text = line[first];
            arguments.Add(("Formula1", kind == 3 && !text.StartsWith('=') ? text.Replace(",", CultureInfo.CurrentCulture.TextInfo.ListSeparator) : Local(sheet, text, line.Quoted.Contains(first))));
        }
        if (line.Words.Count > first + 1)
            arguments.Add(("Formula2", Local(sheet, line[first + 1], line.Quoted.Contains(first + 1))));
        range.Select();
        ExcelSession.Call((object)validation, "Add", [.. arguments]);
        if (line.Flag("blank") is { } blank)
            validation.IgnoreBlank = blank;
        if (line.Flag("dropdown") is { } dropdown)
            validation.InCellDropdown = dropdown;
        if (line.Get("title") is { } title)
            validation.ErrorTitle = title;
        if (line.Get("error") is { } error)
            validation.ErrorMessage = error;
        if (line.Get("ptitle") is { } promptTitle)
            validation.InputTitle = promptTitle;
        if (line.Get("prompt") is { } prompt)
            validation.InputMessage = prompt;
        if (line.Flag("show-error") is { } showError)
            validation.ShowError = showError;
        if (line.Flag("show-input") is { } showInput)
            validation.ShowInput = showInput;
    }

    static readonly Dictionary<string, int> Periods = new()
    {
        ["today"] = 0, ["yesterday"] = 1, ["last7Days"] = 2, ["thisWeek"] = 3, ["lastWeek"] = 4, ["lastMonth"] = 5, ["tomorrow"] = 6, ["nextWeek"] = 7, ["nextMonth"] = 8, ["thisMonth"] = 9,
    };

    static readonly Dictionary<string, int> IconSets = new()
    {
        ["3Arrows"] = 1, ["3ArrowsGray"] = 2, ["3Flags"] = 3, ["3TrafficLights1"] = 4, ["3TrafficLights2"] = 5, ["3Signs"] = 6, ["3Symbols"] = 7, ["3Symbols2"] = 8, ["4Arrows"] = 9, ["4ArrowsGray"] = 10,
        ["4RedToBlack"] = 11, ["4Rating"] = 12, ["4TrafficLights"] = 13, ["5Arrows"] = 14, ["5ArrowsGray"] = 15, ["5Rating"] = 16, ["5Quarters"] = 17, ["3Stars"] = 18, ["3Triangles"] = 19, ["5Boxes"] = 20,
    };

    /// <summary>A threshold as a script writes it: min, max, num:5, percent:10, percentile:50, formula:=A1, automin, automax.</summary>
    static void Threshold(dynamic sheet, dynamic criterion, string text, bool bar = false)
    {
        var cut = text.IndexOf(':');
        var kind = cut < 0 ? text : text[..cut];
        var type = kind switch { "min" => 1, "max" => 2, "num" => 0, "percent" => 3, "percentile" => 5, "formula" => 4, "automin" => 6, "automax" => 7, _ => throw new FormatException(text) };
        object? value = cut < 0 ? null : kind == "formula" ? Local(sheet, "=" + text[(cut + 1)..], true) : double.Parse(text.AsSpan(cut + 1), CultureInfo.InvariantCulture);
        if (bar)
        {
            if (value == null)
                criterion.Modify(type);
            else
                criterion.Modify(type, value);
            return;
        }
        criterion.Type = type;
        if (value != null)
            criterion.Value = value;
    }

    static void Condition(dynamic app, dynamic sheet, MakeLine line)
    {
        // Several areas are put together: their list is written in the user's language.
        dynamic? areas = null;
        foreach (var area in line[0].Split(','))
            areas = areas == null ? sheet.Range[area] : app.Union(areas, sheet.Range[area]);
        dynamic range = areas!;
        sheet.Activate();
        range.Select();
        dynamic conditions = range.FormatConditions;
        object Text(int word) => Local(sheet, line[word], line.Quoted.Contains(word));
        dynamic Add(params (string, object)[] arguments)
        {
            range.Select();
            return ExcelSession.Call((object)conditions, "Add", arguments)!;
        }
        dynamic condition;
        switch (line[1])
        {
            case "cell":
                {
                    var arguments = new List<(string, object)> { ("Type", 1), ("Operator", Operators[line[2]]), ("Formula1", Text(3)) };
                    if (line.Words.Count > 4)
                        arguments.Add(("Formula2", Text(4)));
                    condition = Add([.. arguments]);
                    break;
                }
            case "formula":
                condition = Add(("Type", 2), ("Formula1", Text(2)));
                break;
            case "text":
                condition = Add(("Type", 9), ("String", line[3]), ("TextOperator", line[2] switch { "contains" => 0, "notContains" => 1, "begins" => 2, _ => 3 }));
                break;
            case "period":
                condition = Add(("Type", 11), ("DateOperator", Periods[line[2]]));
                break;
            case "blanks":
                condition = Add(("Type", 10));
                break;
            case "noblanks":
                condition = Add(("Type", 13));
                break;
            case "errors":
                condition = Add(("Type", 16));
                break;
            case "noerrors":
                condition = Add(("Type", 17));
                break;
            case "top" or "bottom":
                condition = conditions.AddTop10();
                condition.TopBottom = line[1] == "top" ? 1 : 0;
                condition.Rank = int.Parse(line[2], CultureInfo.InvariantCulture);
                condition.Percent = line.Flag("percent") ?? false;
                break;
            case "average":
                condition = conditions.AddAboveAverage();
                condition.AboveBelow = line[2] switch { "above" => 0, "below" => 1, "equalAbove" => 2, "equalBelow" => 3, "aboveDeviation" => 4, _ => 5 };
                if (line.Number_("deviation") is { } deviation)
                    condition.NumStdDev = (int)deviation;
                break;
            case "duplicate" or "unique":
                condition = conditions.AddUniqueValues();
                condition.DupeUnique = line[1] == "duplicate" ? 1 : 0;
                break;
            case "scale":
                {
                    var points = line.Words.Count - 2;
                    condition = conditions.AddColorScale(points);
                    for (var i = 0; i < points; i++)
                    {
                        var text = line[i + 2];
                        var cut = text.LastIndexOf('#');
                        dynamic criterion = condition.ColorScaleCriteria[i + 1];
                        Threshold(sheet, criterion, text[..(cut - 1)]);
                        Color(criterion.FormatColor, text[cut..]);
                    }
                    return;
                }
            case "bar":
                {
                    condition = conditions.AddDatabar();
                    Color(condition.BarColor, line[2]);
                    if (line.Get("min") is { } min)
                        Threshold(sheet, condition.MinPoint, min, bar: true);
                    if (line.Get("max") is { } max)
                        Threshold(sheet, condition.MaxPoint, max, bar: true);
                    if (line.Flag("value") is { } value)
                        condition.ShowValue = value;
                    if (line.Flag("solid") is { } solid)
                        condition.BarFillType = solid ? 0 : 1;
                    if (line.Get("border") is { } border)
                    {
                        condition.BarBorder.Type = 1;
                        Color(condition.BarBorder.Color, border);
                    }
                    if (line.Get("negative") is { } negative)
                    {
                        condition.NegativeBarFormat.ColorType = 0;
                        Color(condition.NegativeBarFormat.Color, negative);
                    }
                    if (line.Get("axis") is { } axis)
                        condition.AxisPosition = axis switch { "middle" => 1, "none" => 2, _ => 0 };
                    if (line.Get("direction") is { } direction)
                        condition.Direction = direction switch { "ltr" => -5003, "rtl" => -5004, _ => -5002 };
                    return;
                }
            case "icons":
                {
                    condition = conditions.AddIconSetCondition();
                    condition.IconSet = sheet.Parent.IconSets[IconSets[line[2]]];
                    if (line.Flag("reverse") is { } reverse)
                        condition.ReverseOrder = reverse;
                    if (line.Flag("value") is { } value)
                        condition.ShowIconOnly = !value;
                    for (var i = 3; i < line.Words.Count; i++)
                    {
                        var text = line[i];
                        dynamic criterion = condition.IconCriteria[i - 1];
                        if (text.StartsWith('>'))
                        {
                            criterion.Operator = 5;
                            text = text[1..];
                        }
                        Threshold(sheet, criterion, text);
                    }
                    // Icons picked one by one: pick=none,3Flags:1,3Arrows:3.
                    if (line.Get("pick") is { } picked)
                    {
                        foreach (var (icon, at) in picked.Split(',').Select((icon, at) => (icon, at)))
                            condition.IconCriteria[at + 1].Icon = Checks.IconSets.Icon(icon);
                    }
                    if (line.Flag("first") == true)
                        condition.SetFirstPriority();
                    return;
                }
            default:
                throw new FormatException($"Line {line.Number}: '{line[1]}' is no condition.");
        }
        Look(condition, line, condition: true);
        if (line.Get("border") is { } edge)
        {
            var parts = edge.Split(',');
            foreach (var side in new[] { -4131, -4152, -4160, -4107 })
                Line(condition.Borders[side], parts[0], parts.Length > 1 ? parts[1] : null);
        }
        condition.StopIfTrue = line.Flag("stop") ?? false;
        if (line.Flag("first") == true)
            condition.SetFirstPriority();
    }

    static void View(dynamic window, dynamic sheet, MakeLine line)
    {
        if (line.Get("mode") is { } mode)
            window.View = mode switch { "breaks" => 2, "layout" => 3, _ => 1 };
        if (line.Number_("zoom") is { } zoom)
            window.Zoom = (int)zoom;
        if (line.Flag("gridlines") is { } gridlines)
            window.DisplayGridlines = gridlines;
        if (line.Get("gridcolor") is { } color)
            Color(new GridColor(window), color);
        if (line.Flag("headings") is { } headings)
            window.DisplayHeadings = headings;
        if (line.Flag("zeros") is { } zeros)
            window.DisplayZeros = zeros;
        if (line.Flag("formulas") is { } formulas)
            window.DisplayFormulas = formulas;
        if (line.Flag("rtl") is { } rtl)
            sheet.DisplayRightToLeft = rtl;
        if (line.Flag("outline") is { } outline)
            window.DisplayOutline = outline;
        if (line.Flag("ruler") is { } ruler)
            window.DisplayRuler = ruler;
        if (line.Flag("tabs") is { } tabs)
            window.DisplayWorkbookTabs = tabs;
        if (line.Number_("ratio") is { } ratio)
            window.TabRatio = ratio;
        if (line.Number_("split-row") is { } splitRow)
            window.SplitRow = (int)splitRow;
        if (line.Number_("split-column") is { } splitColumn)
            window.SplitColumn = (int)splitColumn;
        if (line.Number_("row") is { } row)
            window.ScrollRow = (int)row;
        if (line.Number_("column") is { } column)
            window.ScrollColumn = (int)column;
    }

    /// <summary>The color of the grid lines, which a window names otherwise than a font its own.</summary>
    public sealed class GridColor(dynamic window)
    {
        public int Color { set => window.GridlineColor = value; }
        public int ColorIndex { set => window.GridlineColorIndex = value; }
        public int ThemeColor { set => throw new FormatException("Grid lines have no color of the theme."); }
        public double TintAndShade { set => throw new FormatException("Grid lines have no color of the theme."); }
    }

    static void Page(dynamic app, dynamic sheet, MakeLine line)
    {
        dynamic page = sheet.PageSetup;
        double Points(double inches) => (double)app.InchesToPoints(inches);
        if (line.Get("orientation") is { } orientation)
            page.Orientation = orientation == "landscape" ? 2 : 1;
        if (line.Number_("paper") is { } paper)
            page.PaperSize = (int)paper;
        if (line.Number_("scale") is { } scale)
            page.Zoom = (int)scale;
        if (line.Get("fit") is { } fit)
        {
            var parts = fit.Split('x');
            page.Zoom = false;
            page.FitToPagesWide = parts[0] == "0" ? (object)false : int.Parse(parts[0], CultureInfo.InvariantCulture);
            page.FitToPagesTall = parts[1] == "0" ? (object)false : int.Parse(parts[1], CultureInfo.InvariantCulture);
        }
        if (line.Number_("left") is { } left)
            page.LeftMargin = Points(left);
        if (line.Number_("right") is { } right)
            page.RightMargin = Points(right);
        if (line.Number_("top") is { } top)
            page.TopMargin = Points(top);
        if (line.Number_("bottom") is { } bottom)
            page.BottomMargin = Points(bottom);
        if (line.Number_("header") is { } header)
            page.HeaderMargin = Points(header);
        if (line.Number_("footer") is { } footer)
            page.FooterMargin = Points(footer);
        if (line.Flag("center-h") is { } centerH)
            page.CenterHorizontally = centerH;
        if (line.Flag("center-v") is { } centerV)
            page.CenterVertically = centerV;
        if (line.Flag("gridlines") is { } gridlines)
            page.PrintGridlines = gridlines;
        if (line.Flag("headings") is { } headings)
            page.PrintHeadings = headings;
        if (line.Flag("black") is { } black)
            page.BlackAndWhite = black;
        if (line.Flag("draft") is { } draft)
            page.Draft = draft;
        if (line.Get("order") is { } order)
            page.Order = order == "over" ? 2 : 1;
        if (line.Number_("first") is { } first)
            page.FirstPageNumber = (int)first;
        if (line.Get("notes") is { } notes)
            page.PrintComments = notes switch { "end" => 1, "asDisplayed" => 16, _ => None };
        if (line.Get("errors") is { } errors)
            page.PrintErrors = errors switch { "blank" => 1, "dash" => 2, "NA" => 3, _ => 0 };
        if (line.Flag("odd-even") is { } oddEven)
            page.OddAndEvenPagesHeaderFooter = oddEven;
        if (line.Flag("different-first") is { } different)
            page.DifferentFirstPageHeaderFooter = different;
        if (line.Flag("scale-header") is { } scaled)
            page.ScaleWithDocHeaderFooter = scaled;
        if (line.Flag("align-header") is { } aligned)
            page.AlignMarginsHeaderFooter = aligned;
        // Asked in English, Excel takes the codes of headers as files write them.
        if (line.Get("lh") is { } lh) ExcelSession.Set((object)page, "LeftHeader", lh);
        if (line.Get("ch") is { } ch) ExcelSession.Set((object)page, "CenterHeader", ch);
        if (line.Get("rh") is { } rh) ExcelSession.Set((object)page, "RightHeader", rh);
        if (line.Get("lf") is { } lf) ExcelSession.Set((object)page, "LeftFooter", lf);
        if (line.Get("cf") is { } cf) ExcelSession.Set((object)page, "CenterFooter", cf);
        if (line.Get("rf") is { } rf) ExcelSession.Set((object)page, "RightFooter", rf);
        if (line.Get("even-ch") is { } evenHeader) page.EvenPage.CenterHeader.Text = evenHeader;
        if (line.Get("even-cf") is { } evenFooter) page.EvenPage.CenterFooter.Text = evenFooter;
        if (line.Get("first-ch") is { } firstHeader) page.FirstPage.CenterHeader.Text = firstHeader;
        if (line.Get("first-cf") is { } firstFooter) page.FirstPage.CenterFooter.Text = firstFooter;
    }
}
