using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

/// <summary>The engine's side of the lines that do something to a range (see <see cref="OperationLine"/>).</summary>
static class OperationSteps
{
    public static void Do(Workbook book, Worksheet sheet, Step step) => Do(book, sheet, step.Target, OperationLine.Parse(step.Text, step.Line));

    /// <summary>Does an operation to a range of a sheet or to one of its tables.</summary>
    public static void Do(Workbook book, Worksheet sheet, string target, OperationLine line)
    {
        switch (line.Name)
        {
            case "fill":
                try
                {
                    sheet.Fill(target, line.Words[0], Kind(line.Words.Count > 1 ? line.Words[1] : "default"));
                }
                catch (ArgumentException e)
                {
                    // Excel knows one refusal for all of them.
                    throw new InvalidOperationException(e.Message, e);
                }
                break;
            case "filldown": sheet.FillDown(target); break;
            case "fillup": sheet.FillUp(target); break;
            case "fillleft": sheet.FillLeft(target); break;
            case "fillright": sheet.FillRight(target); break;
            case "series":
                sheet.FillSeries(target, line.Has("growth") ? FillKind.Growth : line.Has("autofill") ? FillKind.Automatic : line.Has("weekdays") ? FillKind.Weekdays
                    : line.Has("months") ? FillKind.Months : line.Has("years") ? FillKind.Years : line.Has("days") ? FillKind.Days : FillKind.Linear,
                    line.After("step") ?? 1, line.After("stop"), line.Has("rows"), line.Has("trend"));
                break;
            case "replace":
                sheet.Replace(line.Words[0], line.Words[1], new FindOptions { Range = RangeRef.Parse(target), WholeCell = line.Has("whole"), MatchCase = line.Has("case") });
                break;
            case "dedupe":
                {
                    var range = RangeRef.Parse(target);
                    var headers = line.Has("header") || line.Has("guess") && FreeSlate.Xlsx.Sorting.Sorter.Headed(sheet, range);
                    sheet.RemoveDuplicates(range, Columns(line.Words.Where(w => char.IsDigit(w[0])), range), headers);
                    break;
                }
            case "split":
                sheet.TextToColumns(target, line.Words[0], Splitting(line));
                break;
            case "subtotal":
                {
                    var range = RangeRef.Parse(target);
                    try
                    {
                        sheet.Subtotal(range, Columns([line.Words[0]], range)[0], Function(line.Words[1]), Columns(line.Words.Skip(2).Where(w => char.IsDigit(w[0])), range), !line.Has("add"),
                            line.Has("breaks"), line.Has("above"));
                    }
                    catch (ArgumentException e)
                    {
                        throw new InvalidOperationException(e.Message, e);
                    }
                    break;
                }
            case "unsubtotal": sheet.RemoveSubtotals(RangeRef.Parse(target)); break;
            case "type" or "enter":
                try
                {
                    sheet.Enter(target, line.Words[0]);
                }
                catch (FormatException e)
                {
                    throw new InvalidOperationException(e.Message, e);
                }
                break;
            case "resize" or "unlist" or "totals" or "total" or "headers" or "rename" or "delete" or "addrow" or "delrow" or "addcolumn" or "delcolumn":
                Change(book.Tables[target] ?? throw new InvalidOperationException($"There is no table {target}."), line);
                break;
            default:
                throw new NotSupportedException(line.Name);
        }
    }

    /// <summary>The columns of the sheet that columns of a range, counted from one, are.</summary>
    static int[] Columns(IEnumerable<string> numbers, RangeRef range) => [.. numbers.Select(n => range.Column + int.Parse(n, CultureInfo.InvariantCulture) - 1)];

    static PivotFunction Function(string name) => name switch
    {
        "countnums" => PivotFunction.CountNumbers,
        "stdev" => PivotFunction.StdDev,
        "stdevp" => PivotFunction.StdDevP,
        "var" => PivotFunction.Var,
        "varp" => PivotFunction.VarP,
        _ => Enum.Parse<PivotFunction>(name, ignoreCase: true),
    };

    static TextToColumnsOptions Splitting(OperationLine line)
    {
        var words = line.Words;
        string? Word(string after) => words.IndexOf(after) is >= 0 and var at && at + 1 < words.Count ? words[at + 1] : null;
        string[] kinds = ["general", "text", "mdy", "dmy", "ymd", "myd", "dym", "ydm", "skip"];
        return new TextToColumnsOptions
        {
            Delimiters = (line.Has("tab") ? "\t" : "") + (line.Has("semicolon") ? ";" : "") + (line.Has("comma") ? "," : "") + (line.Has("space") ? " " : "") + (Word("other") is { } other ? other[..1] : ""),
            Consecutive = line.Has("consecutive"),
            Quote = Word("quote") switch { "'" => '\'', "none" => null, _ => '"' },
            Starts = words.IndexOf("fixed") is >= 0 and var at ? [.. words.Skip(at + 1).TakeWhile(w => char.IsDigit(w[0])).Select(w => int.Parse(w, CultureInfo.InvariantCulture))] : null,
            Columns = words.IndexOf("fields") is >= 0 and var from ? [.. words.Skip(from + 1).TakeWhile(w => kinds.Contains(w)).Select(w => (TextColumnKind)Array.IndexOf(kinds, w))] : [],
            DecimalSeparator = Word("decimal")?[0],
            ThousandsSeparator = Word("thousands")?[0],
            TrailingMinus = !line.Has("nominus"),
        };
    }

    /// <summary>What a line does to a table; places count from one there.</summary>
    static void Change(Table table, OperationLine line)
    {
        int? place = line.Words.Count > 0 && int.TryParse(line.Words[0], out var number) ? number - 1 : null;
        switch (line.Name)
        {
            case "resize": table.Resize(line.Words[0]); break;
            case "unlist": table.ConvertToRange(); break;
            case "totals": table.ShowTotals = line.Has("on"); break;
            case "headers": table.ShowHeaders = line.Has("on"); break;
            case "rename": table.Name = line.Words[0]; break;
            case "delete": table.Delete(); break;
            case "addrow": table.AddRow(place); break;
            case "delrow": table.DeleteRow(place!.Value); break;
            case "addcolumn": table.AddColumn(place); break;
            case "delcolumn": table.Columns[place!.Value].Delete(); break;
            case "total":
                table.Columns[place!.Value].TotalsFunction = line.Words[1] switch
                {
                    "sum" => TotalsFunction.Sum,
                    "average" => TotalsFunction.Average,
                    "count" => TotalsFunction.Count,
                    "countnums" => TotalsFunction.CountNumbers,
                    "min" => TotalsFunction.Min,
                    "max" => TotalsFunction.Max,
                    "stddev" => TotalsFunction.StdDev,
                    "var" => TotalsFunction.Var,
                    _ => TotalsFunction.None,
                };
                break;
        }
    }

    public static FillKind Kind(string name) => name == "default" ? FillKind.Automatic : Enum.Parse<FillKind>(name, ignoreCase: true);
}
