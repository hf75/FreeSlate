using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Pivot;

// Calculated fields: a formula over the fields of the cache, which Excel calculates on the sums of the fields it
// names for each cell of the table, subtotals and grand totals alike (never record by record).
sealed partial class PivotLayout
{
    readonly Dictionary<(int Row, int Column, int Field), CellValue> calculated = [];

    /// <summary>The value of a calculated field where a row's and a column's items meet.</summary>
    CellValue Calculated(Node row, Node column, int field, int depth = 0)
    {
        var key = (row.Id, column.Id, field);
        if (calculated.TryGetValue(key, out var known))
            return known;
        CellValue result;
        if (depth > MaxFormulaDepth)
            result = CellError.Reference;
        else
        {
            calculated[key] = CellError.Reference; // a field that names itself, on any way round, is an error
            result = Evaluate(Substituted(cacheFields[field].Formula ?? "", name =>
            {
                var named = FieldNamed(name);
                if (named < 0)
                    return null;
                if (cacheFields[named].IsCalculated)
                    return Calculated(row, column, named, depth + 1);
                // Calculated items take part in the sums a formula of fields calculates with (measured with formulas that only multiply: vbaexcel3/18).
                var sum = itemFormulas.Count > 0 ? ItemsValue(row, column, named, PivotFunction.Sum, -1 - named, 0) : Combined(row, column, named).Result(PivotFunction.Sum, onlyCounts);
                return sum.IsEmpty ? 0 : sum;
            }));
        }
        calculated[key] = result;
        return result;
    }

    const int MaxFormulaDepth = 32;

    /// <summary>The cache field of a name a formula uses (names compare as Excel compares them, case aside); -1 for none.</summary>
    int FieldNamed(string name)
    {
        for (var f = 0; f < cacheFields.Count; f++)
        {
            if (string.Equals(Casing.Folded(cacheFields[f].Name), Casing.Folded(name), StringComparison.Ordinal))
                return f;
        }
        return -1;
    }

    /// <summary>
    /// A calculated field's formula with each field it names put as its value: a field's name stands bare, or in
    /// apostrophes where it holds other characters ('Unit price'); a name followed by a parenthesis is a function's.
    /// A name of no field makes the formula #NAME?.
    /// </summary>
    internal static string? Substituted(string formula, Func<string, CellValue?> value)
    {
        if (formula.Length > MaxFormulaLength)
            return null;
        var text = new StringBuilder(formula.Length + 16);
        var i = 0;
        while (i < formula.Length)
        {
            var c = formula[i];
            if (c == '"')
            {
                var end = i + 1;
                while (end < formula.Length && (formula[end] != '"' || end + 1 < formula.Length && formula[end + 1] == '"' && ++end > 0))
                    end++;
                end = Math.Min(end + 1, formula.Length);
                text.Append(formula, i, end - i);
                i = end;
            }
            else if (c == '\'')
            {
                var name = new StringBuilder();
                var end = i + 1;
                while (end < formula.Length)
                {
                    if (formula[end] == '\'')
                    {
                        if (end + 1 < formula.Length && formula[end + 1] == '\'')
                        {
                            name.Append('\'');
                            end += 2;
                            continue;
                        }
                        break;
                    }
                    name.Append(formula[end++]);
                }
                if (end >= formula.Length || value(name.ToString()) is not { } found)
                    return null;
                Put(text, found);
                i = end + 1;
            }
            else if (char.IsLetter(c) || c is '_' or '\\')
            {
                var end = i + 1;
                while (end < formula.Length && (char.IsLetterOrDigit(formula[end]) || formula[end] is '_' or '.' or '\\'))
                    end++;
                var name = formula[i..end];
                var next = end;
                while (next < formula.Length && formula[next] == ' ')
                    next++;
                if (next < formula.Length && formula[next] == '(')
                    text.Append(name);
                else if (value(name) is { } found)
                    Put(text, found);
                else if (name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || name.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                    text.Append(name);
                else
                    return null;
                i = end;
            }
            else if (char.IsAsciiDigit(c) || c == '.')
            {
                // A number, with its exponent: the letter in 1E+5 is no field's name.
                var end = i + 1;
                while (end < formula.Length && (char.IsAsciiDigit(formula[end]) || formula[end] == '.'))
                    end++;
                if (end < formula.Length && formula[end] is 'e' or 'E')
                {
                    var after = end + 1;
                    if (after < formula.Length && formula[after] is '+' or '-')
                        after++;
                    if (after < formula.Length && char.IsAsciiDigit(formula[after]))
                    {
                        end = after;
                        while (end < formula.Length && char.IsAsciiDigit(formula[end]))
                            end++;
                    }
                }
                text.Append(formula, i, end - i);
                i = end;
            }
            else if (c == '#')
            {
                var end = i + 1;
                while (end < formula.Length && (char.IsLetterOrDigit(formula[end]) || formula[end] is '/' or '!' or '?'))
                    end++;
                text.Append(formula, i, end - i);
                i = end;
            }
            else
            {
                text.Append(c);
                i++;
            }
        }
        return text.ToString();
    }

    const int MaxFormulaLength = 8192;

    /// <summary>Checks the formula of a new calculated field: it is one, and names fields of the cache alone.</summary>
    /// <exception cref="FormatException">It is not.</exception>
    internal static void CheckFormula(string formula, PivotTable table)
    {
        var text = Substituted(formula, name => table.Cache.Field(name) != null ? 1 : null)
            ?? throw new FormatException($"The formula {formula} names something that is no field of the pivot table.");
        table.Workbook.Evaluate("=" + text, table.Sheet);
    }

    static void Put(StringBuilder text, CellValue value)
    {
        if (value.IsError)
            text.Append(CellErrors.Text(value.Error));
        else if (value.IsNumber)
        {
            var number = value.Number.ToString("R", CultureInfo.InvariantCulture);
            text.Append(value.Number < 0 ? "(" + number + ")" : number);
        }
        else if (value.IsLogical)
            text.Append(value.Logical ? "TRUE" : "FALSE");
        else if (value.IsText)
            text.Append('"').Append(value.Text.Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
        else
            text.Append('0');
    }

    /// <summary>A formula with the fields' values in it, calculated as a cell would calculate it; #NAME? for one that names no field.</summary>
    CellValue Evaluate(string? formula)
    {
        if (formula == null)
            return CellError.Name;
        try
        {
            return book.Evaluate("=" + formula, table.Sheet);
        }
        catch (Exception e) when (e is FormatException or NotSupportedException or InvalidOperationException)
        {
            return CellError.Name;
        }
    }
}
