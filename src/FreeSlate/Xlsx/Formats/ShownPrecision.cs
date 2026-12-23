namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// What is left of a number where a workbook calculates with what its cells show (Excel's "Set precision as displayed").
/// Measured with 24 numbers in 60 formats.
/// </summary>
static class ShownPrecision
{
    /// <summary>
    /// A number rounded to what a format shows of it. Formats that show no certain count of places (General, dates and
    /// times, texts, sections without a digit) leave its fifteen digits: 1/3 becomes 0.333333333333333.
    /// </summary>
    public static double Of(double value, NumberFormat format)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        // The sign alone chooses the section, a condition is not asked: "[>100]0.0;0.00" gives 5.126 one decimal.
        var sections = format.NumberSections;
        var section = sections.Length == 0 ? null : value < 0 && sections.Length > 1 ? sections[1] : sections[0];
        var size = Math.Abs(value);
        double rounded;
        if (section is not { Kind: SectionKind.Number, HasDigits: true })
            rounded = Digits15.Of(size).ToDouble();
        else if (section.Fraction)
            rounded = Fraction(section, size);
        else
        {
            // Every digit behind the point counts, "0.0 "x" 0" shows two decimals; a percent sign shows two places
            // more, a comma behind the digits three fewer: "0.00,," leaves 1230000 of 1234567.
            var digits = Digits15.Of(size);
            rounded = digits.Significant(section.Scientific ? 1 + section.DecimalDigits : digits.Point + section.DecimalDigits + 2 * section.Percents - 3 * section.Scaling).ToDouble();
        }
        return value < 0 && rounded != 0 ? -rounded : rounded;
    }

    /// <summary>The value of the fraction shown: 0.3 through "# ?/?" is 2/7 from then on.</summary>
    static double Fraction(FormatSection section, double size)
    {
        var limit = 1L;
        for (var i = 0; i < Math.Min(section.DenominatorDigits, 9); i++)
            limit *= 10;
        var whole = section.IntegerDigits > 0 ? Math.Floor(size) : 0;
        var rest = size - whole;
        var (numerator, denominator) = section.FixedDenominator is > 0 and var named ? (FormatWriter.Count(Digits15.Of(rest), named), named) : FormatWriter.Approximate(rest, limit - 1);
        return whole + (double)numerator / denominator;
    }
}
