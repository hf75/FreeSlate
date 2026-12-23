using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Reads numbers from texts as a region writes them (<c>Number.FromText</c>).</summary>
static class NumberReader
{
    const NumberStyles Any = NumberStyles.Any;

    public static MNumber Read(string text, MCulture culture)
    {
        if (TryRead(text, culture, out var number))
            return number;
        throw MException.Format("The text is no number.", MText.Of(text));
    }

    public static bool TryRead(string text, MCulture culture, out MNumber number)
    {
        number = MNumber.Zero;
        var numbers = culture.Numbers;
        var trimmed = text.AsSpan().Trim();
        if (trimmed.StartsWith("0x", StringComparison.OrdinalIgnoreCase) && trimmed.Length > 2 && trimmed[2..].IndexOfAnyExcept("0123456789abcdefABCDEF") < 0)
        {
            number = MNumber.FromHexadecimal(trimmed[2..]);
            return true;
        }
        var percent = false;
        if (trimmed.EndsWith(numbers.PercentSymbol))
        {
            percent = true;
            trimmed = trimmed[..^numbers.PercentSymbol.Length].TrimEnd();
        }
        if (!double.TryParse(trimmed, Any, numbers, out var real))
            return false;
        if (percent)
        {
            number = MNumber.Of(real / 100);
            return true;
        }
        number = decimal.TryParse(trimmed, Any, numbers, out var exact) && double.IsFinite(real) && (decimal)real != exact ? MNumber.Of(exact) : MNumber.Of(real);
        return true;
    }
}
