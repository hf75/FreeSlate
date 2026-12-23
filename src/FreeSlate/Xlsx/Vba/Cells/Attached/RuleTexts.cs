using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What rules compare with (data validation, conditional formats): values and formulas as macros give and read them, and as files write them.</summary>
static class RuleTexts
{
    /// <summary>What a program gives, as the file writes it: a number, a date or a truth value, or a text that says one or is a formula.</summary>
    /// <param name="sheet">The sheet of the rule.</param>
    /// <param name="value">What was given.</param>
    /// <param name="culture">The language its texts are written in.</param>
    /// <param name="from">The cell relative references are meant from.</param>
    /// <param name="to">The cell the file writes the formula for: the first of the rule's.</param>
    /// <returns>Null for nothing.</returns>
    /// <exception cref="VbaException">Error 1004: it is a formula that cannot be read, or an error value.</exception>
    public static string? Filed(Worksheet sheet, VbaValue value, Culture culture, CellRef from, CellRef to)
    {
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        if (value.IsEmpty || value.IsMissing || value.IsNull)
            return null;
        if (value.IsArray)
            throw ExcelErrors.Mismatch();
        if (!value.IsText)
            return CellValues.From(value) is { Kind: not ValueKind.Error } given ? DataValidation.Written(given) : throw ExcelErrors.Failed();
        var text = value.ToText();
        if (text.Length == 0)
            return null;
        if (text[0] == '=')
            return Formula(sheet, text, culture, from, to);
        return DataValidation.Written(culture.ReadEntry(text, sheet.Workbook.Date1904, (sheet.Workbook.Clock?.Invoke() ?? DateTime.Now).Year, true, out _));
    }

    /// <summary>A formula with its equals sign as the file writes it.</summary>
    public static string Formula(Worksheet sheet, string text, Culture culture, CellRef from, CellRef to)
    {
        try
        {
            return sheet.FormulaFromLocal(text, from, to, null, culture)[1..];
        }
        catch (FormatException)
        {
            throw ExcelErrors.Failed();
        }
    }

    /// <summary>A text of the file written for one cell as it is for another; the same text where both are one.</summary>
    public static string? Moved(string? filed, CellRef from, CellRef to) => filed == null || from == to ? filed : FormulaText.At(new Formula(filed, from.Row, from.Column), to.Row, to.Column);

    /// <summary>The number a text of the file is, where it is no formula.</summary>
    public static double? Number(string filed) => double.TryParse(filed, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : null;

    /// <summary>A formula of the file as the user reads it, with its equals sign.</summary>
    public static string Shown(Worksheet sheet, string filed, CellRef from, CellRef at) => "=" + sheet.FormulaToLocal(filed, at, from);

    /// <summary>The first cell of some ranges: that a rule's formulas are written for in the file.</summary>
    public static CellRef First(IReadOnlyList<RangeRef> ranges) => new(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
}
