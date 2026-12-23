using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Reads numbers from texts as a region writes them (<c>Number.FromText</c>).</summary>
static class NumberReader
{
    // Signs before or behind the number, brackets, points, separators wherever they stand, exponents, signs of money.
    const NumberStyles Any = NumberStyles.Any;

    public static MNumber Read(string text, MCulture culture) => TryRead(text, culture, out var number) ? number : throw MException.Format("The text is no number.", MText.Of(text));

    /// <summary>Reads a number, or a percentage with its sign before or behind it. Numbers in base sixteen are none here.</summary>
    public static bool TryRead(string text, MCulture culture, out MNumber number)
    {
        number = MNumber.Zero;
        var numbers = culture.Numbers;
        var digits = text.AsSpan().Trim();
        var percent = false;
        var sign = numbers.PercentSymbol;
        if (digits.EndsWith(sign))
        {
            percent = true;
            digits = digits[..^sign.Length].TrimEnd();
        }
        else if (digits.StartsWith(sign))
        {
            percent = true;
            digits = digits[sign.Length..].TrimStart();
        }
        // Where a narrow blank parts the groups, .NET takes the common one too; Excel's evaluator does not.
        if (numbers.NumberGroupSeparator == "\u202F" && HasBlank(digits) || !double.TryParse(digits, Any, numbers, out var real))
            return false;
        var fits = decimal.TryParse(digits, Any, numbers, out var exact) && (exact != 0 || real == 0);
        number = percent ? fits ? MNumber.Of(exact / 100) : MNumber.Of(real / 100) : fits ? MNumber.FromText(exact, real) : MNumber.Of(real);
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
