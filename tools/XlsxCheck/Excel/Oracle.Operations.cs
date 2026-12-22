using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

// Excel's side of the lines that fill, replace, split and sum up ranges (OperationLine).
public static partial class Oracle
{
    internal static readonly string[] FillKinds = ["default", "copy", "series", "formats", "values", "days", "weekdays", "months", "years", "linear", "growth"];

    /// <summary>Does an operation; what Excel refuses leaves the workbook as it was and is noted, by the line.</summary>
    [SupportedOSPlatform("windows")]
    static void Operate(dynamic book, dynamic sheet, Step step, Dictionary<int, string> refusedSteps)
    {
        try
        {
            Operate(sheet, step.Target, OperationLine.Parse(step.Text, step.Line));
        }
        catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException { InnerException: COMException } && !ExcelSession.IsBusy(e))
        {
            refusedSteps[step.Line] = (e.InnerException ?? e).Message;
        }
    }

    /// <summary>Does an operation to a range of a sheet or to one of its tables.</summary>
    [SupportedOSPlatform("windows")]
    internal static void Operate(dynamic sheet, string target, OperationLine line)
    {
        dynamic range = Questions.IsRange(target) ? sheet.Range[target] : sheet.ListObjects[target];
        switch (line.Name)
        {
            case "fill":
                ExcelSession.Call((object)range, "AutoFill", [("Destination", (object)sheet.Range[line.Words[0]]),
                    ("Type", line.Words.Count > 1 ? Array.IndexOf(FillKinds, line.Words[1]) : 0)]);
                break;
            case "filldown": range.FillDown(); break;
            case "fillup": range.FillUp(); break;
            case "fillleft": range.FillLeft(); break;
            case "fillright": range.FillRight(); break;
            case "series":
                {
                    var kind = line.Has("growth") ? 2 : line.Has("autofill") ? 4 : line.Has("linear") ? -4132 : 3;
                    var arguments = new List<(string, object)>
                    {
                        ("Rowcol", line.Has("rows") ? 1 : 2), ("Type", kind),
                        ("Date", line.Has("weekdays") ? 2 : line.Has("months") ? 3 : line.Has("years") ? 4 : 1),
                    };
                    if (line.After("step") is { } by)
                        arguments.Add(("Step", by));
                    if (line.After("stop") is { } end)
                        arguments.Add(("Stop", end));
                    arguments.Add(("Trend", line.Has("trend")));
                    ExcelSession.Call((object)range, "DataSeries", [.. arguments]);
                    break;
                }
            case "replace":
                ExcelSession.Call((object)range, "Replace", [("What", line.Words[0]), ("Replacement", line.Words[1]), ("LookAt", line.Has("whole") ? 1 : 2),
                    ("SearchOrder", 1), ("MatchCase", line.Has("case")), ("SearchFormat", false), ("ReplaceFormat", false),
                    // As the dialog does it: formulas entered anew may spill.
                    ("FormulaVersion", 1)]);
                break;
            case "dedupe":
                {
                    var columns = line.Words.Where(w => char.IsDigit(w[0])).Select(w => (object)int.Parse(w, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
                    ExcelSession.Call((object)range, "RemoveDuplicates", [("Columns", columns.Length == 1 ? columns[0] : columns), ("Header", line.Has("header") ? 1 : line.Has("guess") ? 0 : 2)]);
                    break;
                }
            case "subtotal":
                {
                    var functions = new Dictionary<string, int>
                    {
                        ["sum"] = -4157, ["count"] = -4112, ["average"] = -4106, ["max"] = -4136, ["min"] = -4139, ["product"] = -4149,
                        ["countnums"] = -4113, ["stdev"] = -4155, ["stdevp"] = -4156, ["var"] = -4164, ["varp"] = -4165,
                    };
                    var totals = line.Words.Skip(2).Where(w => char.IsDigit(w[0])).Select(w => (object)int.Parse(w, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
                    ExcelSession.Call((object)range, "Subtotal", [("GroupBy", int.Parse(line.Words[0], System.Globalization.CultureInfo.InvariantCulture)),
                        ("Function", functions[line.Words[1]]), ("TotalList", totals), ("Replace", !line.Has("add")), ("PageBreaks", line.Has("breaks")),
                        ("SummaryBelowData", line.Has("above") ? 0 : 1)], own: true);
                    break;
                }
            case "unsubtotal": range.RemoveSubtotal(); break;
            case "split":
                Split(sheet, range, line);
                break;
            case "type": range.FormulaLocal = line.Words[0]; break;
            case "enter": range.Formula2Local = line.Words[0]; break;
            case "resize": range.Resize(sheet.Range[line.Words[0]]); break;
            case "unlist": range.Unlist(); break;
            case "delete": range.Delete(); break;
            case "rename": range.Name = line.Words[0]; break;
            case "totals": range.ShowTotals = line.Has("on"); break;
            case "headers": range.ShowHeaders = line.Has("on"); break;
            case "total": range.ListColumns[Place(line)].TotalsCalculation = Array.IndexOf(TotalKinds, line.Words[1]); break;
            case "addrow": ExcelSession.Call((object)range.ListRows, "Add", line.Words.Count > 0 ? [("Position", Place(line))] : []); break;
            case "delrow": range.ListRows[Place(line)].Delete(); break;
            case "addcolumn": ExcelSession.Call((object)range.ListColumns, "Add", line.Words.Count > 0 ? [("Position", Place(line))] : []); break;
            case "delcolumn": range.ListColumns[Place(line)].Delete(); break;
            default:
                throw new NotSupportedException(line.Name);
        }

        static int Place(OperationLine line) => int.Parse(line.Words[0], System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>What a totals row says of a column, in the order of Excel's constants.</summary>
    internal static readonly string[] TotalKinds = ["none", "sum", "average", "count", "countnums", "min", "max", "stddev", "var"];

    /// <summary>
    /// Text to columns: the place, then "fixed" with the columns the fields begin in or the delimiters (tab ; , space or
    /// other X), "consecutive", "quote" with ", ' or none, "fields" with the kind of each (general, text, mdy, dmy,
    /// ymd, skip), "decimal" and "thousands" with their characters, "nominus".
    /// </summary>
    [SupportedOSPlatform("windows")]
    static void Split(dynamic sheet, dynamic range, OperationLine line)
    {
        var words = line.Words;
        string? Word(string after) => words.IndexOf(after) is >= 0 and var at && at + 1 < words.Count ? words[at + 1] : null;
        string[] kinds = ["", "general", "text", "mdy", "dmy", "ymd", "myd", "dym", "ydm", "skip"];
        var fields = words.IndexOf("fields") is >= 0 and var from ? words.Skip(from + 1).TakeWhile(w => Array.IndexOf(kinds, w) > 0).ToList() : [];
        var arguments = new List<(string, object)> { ("Destination", (object)sheet.Range[words[0]]) };
        if (words.IndexOf("fixed") is >= 0 and var at)
        {
            arguments.Add(("DataType", 2));
            var starts = words.Skip(at + 1).TakeWhile(w => char.IsDigit(w[0])).Select(w => int.Parse(w, System.Globalization.CultureInfo.InvariantCulture)).ToList();
            arguments.Add(("FieldInfo", starts.Select((s, i) => (object)new object[] { s, i < fields.Count ? Array.IndexOf(kinds, fields[i]) : 1 }).ToArray()));
        }
        else
        {
            arguments.Add(("DataType", 1));
            arguments.Add(("TextQualifier", Word("quote") switch { "'" => 2, "none" => -4142, _ => 1 }));
            arguments.Add(("ConsecutiveDelimiter", line.Has("consecutive")));
            arguments.Add(("Tab", line.Has("tab")));
            arguments.Add(("Semicolon", line.Has("semicolon")));
            arguments.Add(("Comma", line.Has("comma")));
            arguments.Add(("Space", line.Has("space")));
            arguments.Add(("Other", line.Has("other")));
            if (Word("other") is { } other)
                arguments.Add(("OtherChar", other));
            if (fields.Count > 0)
                arguments.Add(("FieldInfo", fields.Select((f, i) => (object)new object[] { i + 1, Array.IndexOf(kinds, f) }).ToArray()));
        }
        if (Word("decimal") is { } point)
            arguments.Add(("DecimalSeparator", point));
        if (Word("thousands") is { } group)
            arguments.Add(("ThousandsSeparator", group));
        arguments.Add(("TrailingMinusNumbers", !line.Has("nominus")));
        ExcelSession.Call((object)range, "TextToColumns", [.. arguments], own: true);
    }
}
