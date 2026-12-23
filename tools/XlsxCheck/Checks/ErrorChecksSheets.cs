using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>Fills the small sheets of tests/corpus/xlsx/questions/errorchecks with the engine and asks it which checks their cells fail, as ErrorChecksTruth does with Excel.</summary>
static class ErrorChecksSheets
{
    /// <summary>What the engine says of a sheet's cells, written as Excel's answers are, and the cells whose formulas it cannot work out.</summary>
    public static (string Answer, HashSet<string> Missing) Ask(ErrorChecksCheck.Case asked)
    {
        var book = Workbook.Create();
        book.Culture = Culture.DeDE;
        // The day Excel was asked: which texts are days without a year depends on it.
        book.Clock = () => new DateTime(2026, 12, 23, 12, 0, 0);
        var other = book.Sheets[0];
        book.RenameSheet(other, "Other");
        for (var r = 0; r < 5; r++)
            other.SetValue(r, 0, 7);
        var sheet = book.AddSheet("T1");
        var answer = new StringBuilder();
        foreach (var (cells, what, value) in asked.Steps)
        {
            // A step Excel refuses and the engine takes is left out, that the cells after it are the same.
            if (asked.Known.ContainsKey("refused:" + cells) && what != "")
                continue;
            try
            {
                Apply(book, sheet, cells, what, value.Replace("$here", "'T1'", StringComparison.Ordinal).Replace("$3d", "'Other:T1'", StringComparison.Ordinal));
            }
            catch (Exception e) when (e is InvalidOperationException or FormatException or ArgumentException)
            {
                answer.Append("refused:").Append(cells).Append(' ');
            }
        }
        book.Recalculate();
        var rules = asked.Steps.Exists(s => s.What is "list" or "valid");
        var missing = new HashSet<string>(StringComparer.Ordinal);
        foreach (var part in asked.Asked.Split(','))
        {
            foreach (var cell in Cells(RangeRef.Parse(part)))
            {
                if (sheet.Cells.TryGet(cell.Row, cell.Column, out var held) && held is { HasFormula: true, Kind: ValueKind.Empty })
                    missing.Add(cell.ToString());
                var failed = (int)sheet.ErrorChecks(cell.Row, cell.Column);
                if (rules && !sheet.Accepts(cell.Row, cell.Column, sheet[cell.Row, cell.Column]))
                    failed |= 1 << ErrorChecksCheck.Refused - 1;
                if (failed != 0)
                    answer.Append(cell).Append(':').Append(string.Join(',', Enumerable.Range(1, ErrorChecksCheck.Refused).Where(i => (failed >> i - 1 & 1) != 0))).Append(' ');
            }
        }
        return (answer.ToString().TrimEnd(), missing);
    }

    static IEnumerable<CellRef> Cells(RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                yield return new CellRef(r, c);
        }
    }

    static void Apply(Workbook book, Worksheet sheet, string cells, string what, string value)
    {
        if (what == "name")
        {
            book.Names.Set(cells, value.TrimStart('='));
            return;
        }
        var range = RangeRef.Parse(cells);
        switch (what)
        {
            case "" when value.StartsWith('='):
                // A formula given to one cell of a table is that of its column; one given to several cells at once is so
                // where the column has none yet, else it is theirs alone.
                book.FillTableFormulas = range.IsSingleCell || book.Tables.At(sheet, range.Row, range.Column) is { } table && table.Columns[range.Column - table.Range.Column].Formula == null;
                foreach (var cell in Cells(range))
                    sheet.Enter(cell.Row, cell.Column, sheet.FormulaToLocal(value, cell, range.First));
                book.FillTableFormulas = true;
                break;
            case "":
                foreach (var cell in Cells(range))
                {
                    switch (ErrorChecksCheck.Value(value))
                    {
                        case bool said:
                            sheet.SetValue(cell.Row, cell.Column, said);
                            break;
                        case double number:
                            sheet.SetValue(cell.Row, cell.Column, number);
                            break;
                        case string text when text.StartsWith('\''):
                            sheet.Enter(cell.Row, cell.Column, text);
                            break;
                        // A text of digits given to a cell is a number to Excel, unless the cell's format is that of texts.
                        case string text when text.Length > 0 && text.All(char.IsAsciiDigit) && sheet.Style(cell.Row, cell.Column).NumberFormatCode != "@":
                            sheet.SetValue(cell.Row, cell.Column, double.Parse(text, CultureInfo.InvariantCulture));
                            break;
                        case var text:
                            sheet.SetValue(cell.Row, cell.Column, (string)text);
                            break;
                    }
                }
                break;
            case "old":
                foreach (var cell in Cells(range))
                    sheet.SetFormula(cell.Row, cell.Column, sheet.FormulaFromLocal(sheet.FormulaToLocal(value, cell, range.First), cell));
                break;
            case "array":
                sheet.SetArrayFormula(range, sheet.FormulaFromLocal(sheet.FormulaToLocal(value, range.First), range.First));
                break;
            case "typed":
                foreach (var cell in Cells(range))
                    sheet.Enter(cell.Row, cell.Column, value);
                break;
            case "number":
                sheet.Format(range, new FormatChange { NumberFormat = value });
                break;
            case "locked":
                sheet.Format(range, new FormatChange { Locked = value == "1" });
                break;
            case "hide" when char.IsAsciiDigit(cells[0]):
                sheet.HideRows(range.Row, range.LastRow);
                break;
            case "hide":
                sheet.HideColumns(range.Column, range.LastColumn);
                break;
            case "list":
                sheet.SetValidation(range, value.StartsWith('=') ? DataValidation.ListFrom(value) : DataValidation.List(value.Split(',')));
                break;
            case "valid":
                var words = value.Split('|');
                sheet.SetValidation(range, new DataValidation
                {
                    Kind = (ValidationKind)int.Parse(words[0], CultureInfo.InvariantCulture), Operator = Operators[int.Parse(words[1], CultureInfo.InvariantCulture) - 1],
                    First = words[2].TrimStart('='), Second = words.Length > 3 ? words[3].TrimStart('=') : null,
                });
                break;
            case "noblank":
                sheet.SetValidation(range, sheet.Validation(range.Row, range.Column)! with { IgnoreBlank = false });
                break;
            case "table":
                sheet.AddTable(range, value.Length > 0 ? value : null);
                break;
            case "merge":
                sheet.Merge(range);
                break;
            case "protect":
                sheet.Protect();
                break;
            case "clear":
                sheet.ClearCells(range, CellClear.Contents);
                break;
            case "ignore":
                sheet.IgnoreErrors(range, (ErrorCheck)(1 << int.Parse(value, CultureInfo.InvariantCulture) - 1));
                break;
            default:
                throw new NotSupportedException("errorchecks: no word " + what);
        }
    }

    /// <summary>Excel's numbers for comparisons (XlFormatConditionOperator).</summary>
    static readonly ComparisonOperator[] Operators =
    [
        ComparisonOperator.Between, ComparisonOperator.NotBetween, ComparisonOperator.Equal, ComparisonOperator.NotEqual,
        ComparisonOperator.GreaterThan, ComparisonOperator.LessThan, ComparisonOperator.GreaterThanOrEqual, ComparisonOperator.LessThanOrEqual,
    ];
}
