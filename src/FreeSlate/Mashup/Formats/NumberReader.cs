using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Reads numbers from texts as a region writes them (<c>Number.FromText</c>).</summary>
static class NumberReader
{
    // Signs before or behind the number, brackets, points, separators wherever they stand, exponents, signs of money.
    const NumberStyles Any = NumberStyles.Any;

    public static MNumber Read(string text, MCulture culture) => TryRead(text, culture, out var number) ? number : throw MException.Format("The text is no number.", MText.Of(text));

    /// <summary>
    /// Reads a number, or a percentage: the percent sign and a minus sign stand before or behind it, in any order ("-%5",
    /// "- % 5", "5-%", "5% -"). Of a percentage a plus sign or brackets belong to the number, "%+5" and "%(5)", and may not
    /// stand outside, "+%5" and "(5%)"; it is divided as a decimal, which cannot hold "1e300%" (all of it measured). Numbers
    /// in base sixteen are none here.
    /// </summary>
    public static bool TryRead(string text, MCulture culture, out MNumber number)
    {
        number = MNumber.Zero;
        var numbers = culture.Numbers;
        var digits = text.AsSpan().Trim();
        var (sign, minus) = (numbers.PercentSymbol, numbers.NegativeSign);
        var (isPercentage, isNegative) = (false, false);
        while (digits.Contains(sign, StringComparison.Ordinal) || isPercentage)
        {
            if (!isPercentage && TakesOff(ref digits, sign))
                isPercentage = true;
            else if (!isNegative && TakesOff(ref digits, minus))
                isNegative = true;
            else if (!isPercentage || digits.StartsWith(minus) || digits.EndsWith(minus))
                return false;
            else
                break;
        }
        // Where a narrow blank parts the groups, .NET takes the common one too; Excel's evaluator does not.
        if (numbers.NumberGroupSeparator == "\u202F" && HasBlank(digits) || !double.TryParse(digits, Any, numbers, out var real))
            return false;
        var fits = decimal.TryParse(digits, Any, numbers, out var exact) && (exact != 0 || real == 0);
        number = fits ? MNumber.FromText(exact, real) : MNumber.Of(real);
        if (!isPercentage)
            return true;
        if (!number.TryDecimal(out var hundredfold))
            throw MException.Expression("The number is too large for a decimal, which percentages are divided as.", number);
        number = MNumber.Of(isNegative ? -(hundredfold / 100) : hundredfold / 100);
        return true;
    }

    /// <summary>Takes a sign away that stands behind the digits, or before them, and the blanks beside it.</summary>
    static bool TakesOff(ref ReadOnlySpan<char> digits, string sign)
    {
        if (sign.Length == 0)
            return false;
        if (digits.EndsWith(sign))
            digits = digits[..^sign.Length].TrimEnd();
        else if (digits.StartsWith(sign))
            digits = digits[sign.Length..].TrimStart();
        else
            return false;
        return true;
    }

    /// <summary>Whether there is a blank between two digits.</summary>
    static bool HasBlank(ReadOnlySpan<char> text)
    {
        for (var i = 1; i < text.Length - 1; i++)
        {
            if (text[i] == ' ' && char.IsAsciiDigit(text[i - 1]) && char.IsAsciiDigit(text[i + 1]))
                return true;
        }
        return false;
    }
}
