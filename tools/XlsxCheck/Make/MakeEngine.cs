using System.Globalization;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

using CellBorder = FreeSlate.Xlsx.Styles.CellBorder;
using GradientFill = FreeSlate.Xlsx.Styles.GradientFill;

/// <summary>The engine's side of the scripts: every line done through the public interface.</summary>
public static class MakeEngine
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    /// <summary>What the workbook made of a block's lines says, and what was refused.</summary>
    public static (List<string> Facts, byte[] File) Make(MakeBlock block)
    {
        using var book = Workbook.Open(block.Base());
        // Excel's answers were written down in 2026, the year it gives a date typed without one.
        book.Clock = () => new DateTime(2026, 12, 20, 12, 0, 0);
        var refused = Do(book, block, block.Lines);
        foreach (var words in Extensions.Words)
            words.Finish(book);
        var file = book.ToArray();
        return ([.. refused, .. MakeFacts.Read(file, block.FitsRows)], file);
    }

    /// <summary>Does lines of a block one after the other.</summary>
    /// <returns>Those that were refused.</returns>
    public static List<string> Do(Workbook book, MakeBlock block, List<MakeLine> lines)
    {
        var refused = new List<string>();
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        foreach (var line in lines)
        {
            try
            {
                if (line.Op == "sheet")
                    sheet = book.Sheet(line[0]) ?? throw new InvalidDataException($"Line {line.Number}: there is no sheet {line[0]}.");
                else
                    Apply(book, sheet, line);
            }
            catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException or PasswordException)
            {
                refused.Add("refused " + line.Source);
                if (Environment.GetEnvironmentVariable("MAKE_VERBOSE") != null)
                    Console.WriteLine($"    {block.Name}: {line.Source}: {e.Message}");
            }
        }
        return refused;
    }

    static double Number(string text) => double.Parse(text, Invariant);

    public static StyleColor Color(string text)
    {
        if (text[0] == '#')
            return StyleColor.FromRgb(uint.Parse(text.AsSpan(1), NumberStyles.AllowHexSpecifier, Invariant));
        var parts = text.Split(':');
        return parts[0] switch
        {
            "theme" => StyleColor.FromTheme(int.Parse(parts[1], Invariant), parts.Length > 2 ? Number(parts[2]) : 0),
            // A program counts the colors of the palette from 1, a file from 8.
            "index" => StyleColor.FromPalette(int.Parse(parts[1], Invariant) + 7),
            _ => StyleColor.Automatic,
        };
    }

    static readonly string[] LineNames = ["none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];

    internal static BorderStyle LineStyle(string name) => Enum.Parse<BorderStyle>(name, ignoreCase: true);

    static readonly Dictionary<string, HorizontalAlignment> Horizontal = new()
    {
        ["general"] = HorizontalAlignment.General, ["left"] = HorizontalAlignment.Left, ["center"] = HorizontalAlignment.Center, ["right"] = HorizontalAlignment.Right, ["fill"] = HorizontalAlignment.Fill,
        ["justify"] = HorizontalAlignment.Justify, ["across"] = HorizontalAlignment.CenterContinuous, ["distributed"] = HorizontalAlignment.Distributed,
    };

    internal static FormatChange Look(MakeLine line, CellFill? had = null)
    {
        CellFill? fill = null;
        if (line.Has("pattern") || line.Has("fill") || line.Has("ink"))
        {
            var pattern = line.Get("pattern") is { } name ? Enum.Parse<FillPattern>(name, ignoreCase: true) : (FillPattern?)null;
            var ground = line.Get("fill") is { } color && color != "none" ? Color(color) : (StyleColor?)null;
            var ink = line.Get("ink") is { } inked ? Color(inked) : (StyleColor?)null;
            fill = line.Get("fill") == "none" || pattern == FillPattern.None ? CellFill.None
                : pattern is null or FillPattern.Solid && ink == null && ground is { } solid ? CellFill.Solid(solid)
                : CellFill.Patterned(pattern ?? had?.Pattern ?? FillPattern.Solid, ink, ground ?? had?.Background);
        }
        return new FormatChange
        {
            NumberFormat = line.Get("number"), FontName = line.Get("font"), FontSize = line.Number_("size"), Bold = line.Flag("bold"), Italic = line.Flag("italic"), Strike = line.Flag("strike"),
            Underline = line.Get("underline") is { } underline ? Enum.Parse<UnderlineStyle>(underline, ignoreCase: true) : null,
            VerticalAlign = line.Get("script") switch { null => null, "super" => FontVerticalAlign.Superscript, "sub" => FontVerticalAlign.Subscript, _ => FontVerticalAlign.Baseline },
            FontColor = line.Get("color") is { } fontColor ? Color(fontColor) : null, Fill = fill, Horizontal = line.Get("h") is { } h ? Horizontal[h] : null,
            Vertical = line.Get("v") is { } v ? Enum.Parse<VerticalAlignment>(v, ignoreCase: true) : null, WrapText = line.Flag("wrap"), ShrinkToFit = line.Flag("shrink"), Indent = (int?)line.Number_("indent"),
            TextRotation = line.Get("rotation") is { } rotation ? rotation == "stacked" ? 255 : int.Parse(rotation, Invariant) : null,
            ReadingOrder = line.Get("order") switch { null => null, "ltr" => 1, "rtl" => 2, _ => 0 }, JustifyLastLine = line.Flag("last"), Locked = line.Flag("locked"), FormulaHidden = line.Flag("hidden"),
        };
    }

    static readonly Dictionary<string, BorderSides> Sides = new()
    {
        ["left"] = BorderSides.Left, ["top"] = BorderSides.Top, ["bottom"] = BorderSides.Bottom, ["right"] = BorderSides.Right, ["inside-v"] = BorderSides.InsideVertical, ["inside-h"] = BorderSides.InsideHorizontal,
        ["down"] = BorderSides.DiagonalDown, ["up"] = BorderSides.DiagonalUp, ["outline"] = BorderSides.Outline, ["inside"] = BorderSides.Inside, ["all"] = BorderSides.All,
    };

    static ComparisonOperator Operator(string name) => Enum.Parse<ComparisonOperator>(name, ignoreCase: true);

    /// <summary>A value as a script writes it: a text in quotes, a formula with its equals sign, a number.</summary>
    static CellValue Value(MakeLine line, int word) => !line.Quoted.Contains(word) && double.TryParse(line[word], NumberStyles.Float, Invariant, out var number) ? number : line[word];

    static void Lines(string range, Action<int, int> rows, Action<int, int> columns)
    {
        foreach (var part in range.Split(','))
        {
            var area = RangeRef.Parse(part);
            if (char.IsDigit(part[0]))
                rows(area.Row, area.LastRow);
            else
                columns(area.Column, area.LastColumn);
        }
    }

    internal static void Apply(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "set":
                {
                    var cell = RangeRef.Parse(line[0]);
                    if (!sheet.CanEdit(cell.Row, cell.Column))
                        throw new InvalidOperationException("The cell is protected.");
                    if (line[1].StartsWith('='))
                    {
                        sheet.SetFormula(cell.Row, cell.Column, line[1]);
                        // Excel has the value at once, and what fits a column depends on it.
                        sheet.Workbook.Recalculate();
                    }
                    else
                    {
                        for (var row = cell.Row; row <= cell.LastRow; row++)
                        {
                            for (var column = cell.Column; column <= cell.LastColumn; column++)
                                sheet.SetValue(row, column, line[1] is "TRUE" or "FALSE" && !line.Quoted.Contains(1) ? line[1] == "TRUE" : Value(line, 1));
                        }
                    }
                    break;
                }
            case "format":
                sheet.Format(line[0], Look(line, sheet.Style(RangeRef.Parse(line[0].Split(',')[0]).Row, RangeRef.Parse(line[0].Split(',')[0]).Column).Fill));
                break;
            case "clear-formats":
                sheet.ClearCells(line[0], CellClear.Formats);
                break;
            case "gradient":
                {
                    var stops = line.Words.Skip(1).Select(stop => stop.IndexOf(':') is var cut ? new GradientStop(Number(stop[..cut]), Color(stop[(cut + 1)..])) : default).ToArray();
                    var edges = line.Get("path")?.Split(',').Select(Number).ToArray();
                    sheet.Format(line[0], new FormatChange { Fill = edges != null ? CellFill.FromInside(edges[0], edges[1], edges[2], edges[3], stops) : CellFill.Linear(line.Number_("degree") ?? 0, stops) });
                    break;
                }
            case "border":
                {
                    var (sides, color) = (Sides[line[1]], line.Get("color") is { } named ? Color(named) : (StyleColor?)null);
                    if (sheet.PivotTables.Count == 0)
                    {
                        sheet.SetBorder(line[0], sides, LineStyle(line[2]), color);
                        break;
                    }
                    // Side by side, as Excel is asked: a pivot table notes each call by itself.
                    var range = RangeRef.Parse(line[0]);
                    foreach (var side in new[] { BorderSides.DiagonalDown, BorderSides.DiagonalUp, BorderSides.Left, BorderSides.Top, BorderSides.Bottom, BorderSides.Right, BorderSides.InsideVertical, BorderSides.InsideHorizontal })
                    {
                        if ((sides & side) != 0 && (side != BorderSides.InsideVertical || range.Columns > 1) && (side != BorderSides.InsideHorizontal || range.Rows > 1))
                            sheet.SetBorder(line[0], side, LineStyle(line[2]), color);
                    }
                    break;
                }
            case "style":
                sheet.SetNamedStyle(line[0], line[1]);
                break;
            case "add-style":
                {
                    (Worksheet, int, int)? like = line.Get("from") is { } ? RangeRef.Parse(line[1]) is var cell ? (sheet, cell.Row, cell.Column) : null : null;
                    book.AddNamedStyle(line[0], Look(line), like: like);
                    break;
                }
            case "change-style":
                book.ChangeNamedStyle(line[0], Look(line));
                break;
            case "theme-color":
                book.Theme = book.Theme.WithColor(int.Parse(line[0], CultureInfo.InvariantCulture), Convert.ToUInt32(line[1][1..], 16));
                break;
            case "theme-fonts":
                book.Theme = book.Theme with { HeadingFont = line[0], BodyFont = line[1] };
                break;
            case "properties":
                book.SetProperties(new DocumentProperties
                {
                    Title = line.Get("title"), Subject = line.Get("subject"), Author = line.Get("author"), Keywords = line.Get("keywords"), Comments = line.Get("comments"),
                    Category = line.Get("category"), Status = line.Get("status"), Company = line.Get("company"), Manager = line.Get("manager"),
                });
                break;
            case "property":
                book.SetCustomProperty(line[0], line.Words.Count < 2 ? null : line[1] switch
                {
                    "true" => true, "false" => false,
                    var text when int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var whole) => whole,
                    var text when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) => number,
                    var text => text,
                });
                break;
            case "delete-style":
                book.DeleteNamedStyle(line[0]);
                break;
            case "width":
                if (line[1] == "auto")
                {
                    // Excel has calculated by then.
                    sheet.Workbook.Calculate();
                    sheet.AutoFitColumns(line[0]);
                }
                else
                    sheet.SetColumnWidth(line[0], line[1] == "default" ? null : Number(line[1]));
                break;
            case "height":
                if (line[1] == "auto")
                {
                    sheet.Workbook.Calculate();
                    sheet.AutoFitRows(line[0]);
                }
                else
                    sheet.SetRowHeight(line[0], line[1] == "default" ? null : Number(line[1]));
                break;
            case "standard-width":
                sheet.StandardWidth = Number(line[0]);
                break;
            case "hide":
                Lines(line[0], sheet.HideRows, sheet.HideColumns);
                break;
            case "unhide":
                Lines(line[0], sheet.ShowRows, sheet.ShowColumns);
                break;
            case "group":
                Lines(line[0], sheet.GroupRows, sheet.GroupColumns);
                break;
            case "ungroup":
                Lines(line[0], sheet.UngroupRows, sheet.UngroupColumns);
                break;
            case "outline-levels":
                sheet.ShowOutlineLevels(int.Parse(line[0], Invariant), int.Parse(line[1], Invariant));
                break;
            case "details":
                Lines(line[0], (row, _) => sheet.SetRowDetails(row, line[1] == "show"), (column, _) => sheet.SetColumnDetails(column, line[1] == "show"));
                break;
            case "clear-outline":
                sheet.ClearOutline(RangeRef.Parse(line[0]));
                break;
            case "summary":
                if (line.Get("rows") is { } rowsAt)
                    sheet.SummaryBelow = rowsAt != "above";
                if (line.Get("columns") is { } columnsAt)
                    sheet.SummaryRight = columnsAt != "left";
                break;
            case "merge":
                sheet.Merge(line[0], line.Words.Count > 1 && line[1] == "across");
                break;
            case "unmerge":
                sheet.Unmerge(line[0]);
                break;
            case "link":
                if (line.Get("url") is { Length: > 0 } url)
                    sheet.SetHyperlink(line[0], url, line.Get("text"), line.Get("place"), line.Get("tip"));
                else
                    sheet.SetHyperlinkToPlace(line[0], line.Get("place")!, line.Get("text"), line.Get("tip"));
                break;
            case "unlink":
                sheet.RemoveHyperlinks(line[0]);
                break;
            case "clear-links":
                sheet.RemoveHyperlinks(line[0], keepFormats: true);
                break;
            case "note" or "change-note" or "show-note" or "delete-note":
                {
                    var cell = RangeRef.Parse(line[0]).First;
                    if (line.Op == "note")
                    {
                        if (sheet.Note(cell.Row, cell.Column) != null)
                            throw new InvalidOperationException("The cell has a note.");
                        sheet.SetNote(cell.Row, cell.Column, line[1], width: line.Number_("width"), height: line.Number_("height"));
                        if (line.Flag("visible") == true)
                            sheet.ShowNote(cell.Row, cell.Column, true);
                    }
                    else if (line.Op == "change-note")
                        sheet.SetNote(cell.Row, cell.Column, line[1]);
                    else if (line.Op == "show-note")
                        sheet.ShowNote(cell.Row, cell.Column, line[1] == "1");
                    else
                        sheet.RemoveNote(cell.Row, cell.Column);
                    break;
                }
            case "validate":
                sheet.Activate();
                sheet.SetValidation(line[0], Validation(line));
                break;
            case "unvalidate":
                sheet.RemoveValidation(line[0]);
                break;
            case "condition":
                sheet.Activate();
                sheet.AddConditionalFormat(line[0], Condition(line), line.Flag("first") ?? false);
                break;
            case "clear-conditions":
                sheet.ClearConditionalFormats(line[0]);
                break;
            case "name":
                book.Names.Set(line[0], line[1]).Hidden = line.Flag("visible") == false;
                break;
            case "local-name":
                book.Names.Set(line[0], line[1], sheet);
                break;
            case "delete-name":
                book.Names.Remove(line[0]);
                break;
            case "freeze":
                {
                    sheet.Activate();
                    var cell = RangeRef.Parse(line[0]);
                    sheet.FreezePanes(cell.Row, cell.Column);
                    break;
                }
            case "unfreeze":
                sheet.Activate();
                sheet.UnfreezePanes();
                break;
            case "select":
                sheet.Activate();
                sheet.Select(line[0]);
                break;
            case "activate":
                sheet.Activate();
                break;
            case "view":
                View(book, sheet, line);
                break;
            case "tab":
                sheet.TabColor = line[0] == "none" ? null : Color(line[0]);
                break;
            case "visible":
                sheet.Visibility = line[0] switch { "hidden" => SheetVisibility.Hidden, "very" => SheetVisibility.VeryHidden, _ => SheetVisibility.Visible };
                break;
            case "page":
                Page(sheet, line);
                break;
            case "print-area":
                sheet.SetPrintArea(line[0] == "none" ? null : line[0]);
                break;
            case "print-titles":
                {
                    string? Titles(string key, RangeRef? now) => line.Get(key) is { } given ? given == "none" ? null : given : now?.ToMarkup();
                    sheet.SetPrintTitles(Titles("rows", sheet.PrintTitleRows), Titles("columns", sheet.PrintTitleColumns));
                    break;
                }
            case "sparks":
                {
                    var type = line[1] switch { "line" => SparklineType.Line, "column" => SparklineType.Column, _ => SparklineType.WinLoss };
                    sheet.AddSparklines(line[0], line[2], type);
                    if (line.Named.Count > 0)
                        sheet.SetSparklineLook(line[0], Sparks(sheet.SparklineGroup(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Column)!.Look, line));
                    break;
                }
            case "change-sparks":
                sheet.SetSparklineLook(line[0], Sparks(sheet.SparklineGroup(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Column)!.Look, line));
                break;
            case "spark-data":
                sheet.SetSparklineSource(line[0], line[1]);
                break;
            case "spark-place":
                sheet.MoveSparkline(line[0], line[1]);
                break;
            case "group-sparks":
                sheet.GroupSparklines(line[0], line.Words.Count > 1 ? line[1] : null);
                break;
            case "ungroup-sparks":
                sheet.UngroupSparklines(line[0]);
                break;
            case "unspark" or "unspark-groups":
                sheet.RemoveSparklines(line[0], line.Op == "unspark-groups");
                break;
            case "break":
                {
                    var cell = RangeRef.Parse(line[1]);
                    if (line[0] == "row")
                        sheet.AddRowBreak(cell.Row);
                    else
                        sheet.AddColumnBreak(cell.Column);
                    break;
                }
            case "clear-breaks":
                sheet.ClearPageBreaks();
                break;
            case "protect":
                {
                    var allow = line.Get("select") switch { "none" => SheetAllowances.None, "unlocked" => SheetAllowances.SelectUnlockedCells, _ => SheetAllowances.Usual };
                    foreach (var (key, allowance) in new[]
                    {
                        ("format-cells", SheetAllowances.FormatCells), ("format-columns", SheetAllowances.FormatColumns), ("format-rows", SheetAllowances.FormatRows), ("insert-columns", SheetAllowances.InsertColumns),
                        ("insert-rows", SheetAllowances.InsertRows), ("insert-links", SheetAllowances.InsertHyperlinks), ("delete-columns", SheetAllowances.DeleteColumns), ("delete-rows", SheetAllowances.DeleteRows),
                        ("sort", SheetAllowances.Sort), ("filter", SheetAllowances.AutoFilter), ("pivot", SheetAllowances.PivotTables),
                    })
                        allow |= line.Flag(key) == true ? allowance : 0;
                    allow |= (line.Flag("objects") == false ? SheetAllowances.EditObjects : 0) | (line.Flag("scenarios") == false ? SheetAllowances.EditScenarios : 0);
                    sheet.Protect(line.Get("password"), allow);
                    break;
                }
            case "unprotect":
                sheet.Unprotect(line.Get("password"));
                break;
            case "protect-book":
                book.Protect(line.Get("password"));
                break;
            case "unprotect-book":
                book.Unprotect(line.Get("password"));
                break;
            default:
                if (DrawingsEngine.Apply(sheet, line) || Extensions.WordsOf(line).Any(w => w.Engine(book, sheet, line)))
                    break;
                throw new InvalidDataException($"Line {line.Number}: '{line.Op}' is no operation.");
        }
    }

    static SparklineLook Sparks(SparklineLook look, MakeLine line)
    {
        StyleColor? Its(string name, StyleColor? had) => line.Get(name + "color") is { } color ? Color(color) : had;
        SparklineBound Bound(string end, SparklineBound had) => line.Get(end) switch { null => had, "own" => SparklineBound.Own, "group" => SparklineBound.Group, var value => Number(value) };
        return look with
        {
            Type = line.Get("type") switch { null => look.Type, "line" => SparklineType.Line, "column" => SparklineType.Column, _ => SparklineType.WinLoss },
            LineWeight = line.Number_("weight") ?? look.LineWeight,
            Blanks = line.Get("blanks") switch { null => look.Blanks, "gap" => SparklineBlanks.Gap, "zero" => SparklineBlanks.Zero, _ => SparklineBlanks.Connect },
            ShowHidden = line.Flag("hidden") ?? look.ShowHidden, Dates = line.Get("dates") ?? look.Dates, Axis = line.Flag("axis") ?? look.Axis, RightToLeft = line.Flag("rtl") ?? look.RightToLeft,
            Markers = line.Flag("markers") ?? look.Markers, High = line.Flag("high") ?? look.High, Low = line.Flag("low") ?? look.Low,
            First = line.Flag("first") ?? look.First, Last = line.Flag("last") ?? look.Last, Negative = line.Flag("negative") ?? look.Negative,
            Min = Bound("min", look.Min), Max = Bound("max", look.Max),
            Color = Its("", look.Color), MarkerColor = Its("marker", look.MarkerColor), HighColor = Its("high", look.HighColor), LowColor = Its("low", look.LowColor),
            FirstColor = Its("first", look.FirstColor), LastColor = Its("last", look.LastColor), NegativeColor = Its("negative", look.NegativeColor), AxisColor = Its("axis", look.AxisColor),
        };
    }

    static DataValidation Validation(MakeLine line)
    {
        var kind = Enum.Parse<ValidationKind>(line[1], ignoreCase: true);
        CellValue At(int word) => word < line.Words.Count ? Value(line, word) : default;
        var rule = kind switch
        {
            ValidationKind.Any => new DataValidation(),
            ValidationKind.List => line[2].StartsWith('=') ? DataValidation.ListFrom(line[2]) : line[2].Length == 0 ? throw new ArgumentException("A list has an entry at least.") : DataValidation.List(line[2].Split(',')),
            ValidationKind.Custom => DataValidation.Custom(line[2]),
            ValidationKind.Whole => DataValidation.Whole(Operator(line[2]), At(3), At(4)),
            ValidationKind.Decimal => DataValidation.Decimal(Operator(line[2]), At(3), At(4)),
            ValidationKind.Date => DataValidation.Date(Operator(line[2]), At(3), At(4)),
            ValidationKind.Time => DataValidation.Time(Operator(line[2]), At(3), At(4)),
            _ => DataValidation.TextLength(Operator(line[2]), At(3), At(4)),
        };
        return rule with
        {
            Style = line.Get("style") switch { "warning" => ValidationStyle.Warning, "information" => ValidationStyle.Information, _ => ValidationStyle.Stop }, IgnoreBlank = line.Flag("blank") ?? true,
            DropDown = line.Flag("dropdown") ?? true, ErrorTitle = line.Get("title"), ErrorMessage = line.Get("error"), PromptTitle = line.Get("ptitle"), PromptMessage = line.Get("prompt"),
            ShowError = line.Flag("show-error") ?? true, ShowPrompt = line.Flag("show-input") ?? true,
        };
    }

    static Threshold Threshold(string text)
    {
        var above = text.StartsWith('>');
        if (above)
            text = text[1..];
        var cut = text.IndexOf(':');
        var value = cut < 0 ? "" : text[(cut + 1)..];
        return (cut < 0 ? text : text[..cut]) switch
        {
            "min" => FreeSlate.Xlsx.Threshold.Lowest,
            "max" => FreeSlate.Xlsx.Threshold.Highest,
            "automin" => FreeSlate.Xlsx.Threshold.AutoLowest,
            "automax" => FreeSlate.Xlsx.Threshold.AutoHighest,
            "num" => FreeSlate.Xlsx.Threshold.Number(Number(value)),
            "percent" => FreeSlate.Xlsx.Threshold.Percent(Number(value)),
            "percentile" => FreeSlate.Xlsx.Threshold.Percentile(Number(value)),
            _ => FreeSlate.Xlsx.Threshold.Formula(value),
        } with { Above = above };
    }

    static ConditionalRule Condition(MakeLine line)
    {
        var rule = line[1] switch
        {
            "cell" => ConditionalRule.Cell(Operator(line[2]), Value(line, 3), line.Words.Count > 4 ? Value(line, 4) : default),
            "formula" => ConditionalRule.Formula(line[2]),
            "text" => line[2] switch { "contains" => ConditionalRule.Contains(line[3]), "notContains" => ConditionalRule.NotContains(line[3]), "begins" => ConditionalRule.BeginsWith(line[3]), _ => ConditionalRule.EndsWith(line[3]) },
            "period" => ConditionalRule.InPeriod(Enum.Parse<DatePeriod>(line[2], ignoreCase: true)),
            "blanks" => ConditionalRule.Blanks(),
            "noblanks" => ConditionalRule.NoBlanks(),
            "errors" => ConditionalRule.Errors(),
            "noerrors" => ConditionalRule.NoErrors(),
            "top" => ConditionalRule.Top(int.Parse(line[2], Invariant), line.Flag("percent") ?? false),
            "bottom" => ConditionalRule.Lowest(int.Parse(line[2], Invariant), line.Flag("percent") ?? false),
            "average" => line[2] switch
            {
                "above" => ConditionalRule.AboveAverage(),
                "below" => ConditionalRule.BelowAverage(),
                "equalAbove" => ConditionalRule.AboveAverage(orEqual: true),
                "equalBelow" => ConditionalRule.BelowAverage(orEqual: true),
                "aboveDeviation" => ConditionalRule.AboveAverage(deviations: (int)(line.Number_("deviation") ?? 1)),
                _ => ConditionalRule.BelowAverage(deviations: (int)(line.Number_("deviation") ?? 1)),
            },
            "duplicate" => ConditionalRule.Duplicates(),
            "unique" => ConditionalRule.Uniques(),
            "scale" => ConditionalRule.ColorScale([.. line.Words.Skip(2).Select(stop => stop.LastIndexOf('#') is var cut ? new ColorStop(Threshold(stop[..(cut - 1)]), Color(stop[cut..])) : default)]),
            // A bar made by a program has none of what Excel's dialog gives it: its ends are the lowest and the highest value, and negative values have bars alike.
            "bar" => ConditionalRule.DataBar(new DataBarLook
            {
                Color = Color(line[2]), Lowest = Threshold(line.Get("min") ?? "min"), Highest = Threshold(line.Get("max") ?? "max"), ShowValue = line.Flag("value") ?? true, Gradient = line.Flag("solid") != true,
                Border = line.Get("border") is { } edge ? Color(edge) : null, NegativeColor = line.Get("negative") is { } negative ? Color(negative) : null,
                Axis = line.Get("axis") switch { "middle" => DataBarAxis.Middle, _ => DataBarAxis.None },
                Direction = line.Get("direction") switch { "ltr" => DataBarDirection.LeftToRight, "rtl" => DataBarDirection.RightToLeft, _ => DataBarDirection.Context },
            }),
            "icons" => ConditionalRule.IconSet(new IconSetLook { Set = line[2], Reverse = line.Flag("reverse") ?? false, ShowValue = line.Flag("value") ?? true, Thresholds = [.. line.Words.Skip(3).Select(Threshold)],
                Picks = [.. (line.Get("pick")?.Split(',') ?? []).Select(p => p == "none" ? IconPick.None : new IconPick(p[..p.IndexOf(':')], int.Parse(p[(p.IndexOf(':') + 1)..], CultureInfo.InvariantCulture)))] }),
            _ => throw new InvalidDataException($"Line {line.Number}: '{line[1]}' is no condition."),
        };
        var look = Look(line);
        if (rule.Kind is not (ConditionKind.DataBar or ConditionKind.ColorScale or ConditionKind.Icons) && line.Get("border") is { } around)
        {
            var parts = around.Split(',');
            var side = new BorderEdge(LineStyle(parts[0]), parts.Length > 1 ? Color(parts[1]) : null);
            look = look with { Border = new CellBorder { Left = side, Right = side, Top = side, Bottom = side } };
        }
        return rule with { Look = look, StopIfTrue = line.Flag("stop") ?? false };
    }

    static void View(Workbook book, Worksheet sheet, MakeLine line)
    {
        sheet.Activate();
        var view = sheet.View;
        // A program gives the mode first, and the zoom of that mode then.
        if (line.Get("mode") is { } mode)
            sheet.View = view = view with { Mode = mode switch { "breaks" => SheetViewMode.PageBreaks, "layout" => SheetViewMode.PageLayout, _ => SheetViewMode.Normal } };
        view = sheet.View;
        sheet.View = view with
        {
            Zoom = (int)(line.Number_("zoom") ?? view.Zoom), GridLines = line.Flag("gridlines") ?? view.GridLines, GridColor = line.Get("gridcolor") != null ? 10 : view.GridColor,
            Headings = line.Flag("headings") ?? view.Headings, Zeros = line.Flag("zeros") ?? view.Zeros, Formulas = line.Flag("formulas") ?? view.Formulas, RightToLeft = line.Flag("rtl") ?? view.RightToLeft,
            OutlineSymbols = line.Flag("outline") ?? view.OutlineSymbols, Ruler = line.Flag("ruler") ?? view.Ruler,
            TopLeft = new CellRef((int)(line.Number_("row") ?? view.TopLeft.Row + 1) - 1, (int)(line.Number_("column") ?? view.TopLeft.Column + 1) - 1),
        };
        if (line.Has("split-row") || line.Has("split-column"))
            sheet.SplitPanes((int)(line.Number_("split-row") ?? 0), (int)(line.Number_("split-column") ?? 0));
        if (line.Flag("tabs") is { } tabs)
            book.TabsShown = tabs;
        if (line.Number_("ratio") is { } ratio)
            book.TabRatio = ratio;
    }

    static void Page(Worksheet sheet, MakeLine line)
    {
        var page = sheet.PageSetup;
        var margins = page.Margins;
        static PageText Text(PageText had, string? left, string? center, string? right) => new(left ?? had.Left, center ?? had.Center, right ?? had.Right);
        sheet.PageSetup = page with
        {
            Orientation = line.Get("orientation") switch { null => page.Orientation, "landscape" => PageOrientation.Landscape, _ => PageOrientation.Portrait }, PaperSize = (int)(line.Number_("paper") ?? page.PaperSize),
            Scale = (int)(line.Number_("scale") ?? page.Scale), Fit = line.Get("fit")?.Split('x') is { } fit ? new PageFit(int.Parse(fit[0], Invariant), int.Parse(fit[1], Invariant)) : line.Has("scale") ? null : page.Fit,
            Margins = new PageMargins(line.Number_("left") ?? margins.Left, line.Number_("right") ?? margins.Right, line.Number_("top") ?? margins.Top, line.Number_("bottom") ?? margins.Bottom,
                line.Number_("header") ?? margins.Header, line.Number_("footer") ?? margins.Footer),
            CenterHorizontally = line.Flag("center-h") ?? page.CenterHorizontally, CenterVertically = line.Flag("center-v") ?? page.CenterVertically, GridLines = line.Flag("gridlines") ?? page.GridLines,
            Headings = line.Flag("headings") ?? page.Headings, BlackAndWhite = line.Flag("black") ?? page.BlackAndWhite, Draft = line.Flag("draft") ?? page.Draft,
            OverThenDown = line.Get("order") is { } order ? order == "over" : page.OverThenDown, FirstPageNumber = (int?)line.Number_("first") ?? page.FirstPageNumber,
            Notes = line.Get("notes") switch { null => page.Notes, "end" => PrintedNotes.AtEnd, "asDisplayed" => PrintedNotes.AsDisplayed, _ => PrintedNotes.None },
            Errors = line.Get("errors") switch { null => page.Errors, "blank" => PrintedErrors.Blank, "dash" => PrintedErrors.Dash, "NA" => PrintedErrors.NotAvailable, _ => PrintedErrors.Displayed },
            Header = Text(page.Header, line.Get("lh"), line.Get("ch"), line.Get("rh")), Footer = Text(page.Footer, line.Get("lf"), line.Get("cf"), line.Get("rf")),
            DifferentEvenPages = line.Flag("odd-even") ?? page.DifferentEvenPages, EvenHeader = Text(page.EvenHeader, null, line.Get("even-ch"), null), EvenFooter = Text(page.EvenFooter, null, line.Get("even-cf"), null),
            DifferentFirstPage = line.Flag("different-first") ?? page.DifferentFirstPage, FirstHeader = Text(page.FirstHeader, null, line.Get("first-ch"), null), FirstFooter = Text(page.FirstFooter, null, line.Get("first-cf"), null),
            HeadersScale = line.Flag("scale-header") ?? page.HeadersScale, HeadersAlign = line.Flag("align-header") ?? page.HeadersAlign,
        };
    }
}
