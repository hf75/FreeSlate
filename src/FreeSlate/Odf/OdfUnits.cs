using System.Globalization;

namespace FreeSlate.Odf;

/// <summary>The lengths, angles, percentages and colors OpenDocument writes, and the units Office counts in.</summary>
static class OdfUnits
{
    public const double EmuPerPoint = 12700;

    /// <summary>A length in points ("1.27cm", "0.5in", "12pt", "3pc", "10mm", "16px"); null for what is no length (a percentage too).</summary>
    public static double? Points(string? text)
    {
        if (text == null)
            return null;
        var span = text.AsSpan().Trim();
        var end = span.Length;
        while (end > 0 && span[end - 1] is not (>= '0' and <= '9' or '.'))
            end--;
        if (end == 0 || !double.TryParse(span[..end], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) || !double.IsFinite(number))
            return null;
        var unit = span[end..].Trim();
        // Beyond this no page reaches; a hostile number would only overflow later.
        number = Math.Clamp(number, -1e7, 1e7);
        return unit switch
        {
            "cm" => number * 72 / 2.54,
            "mm" => number * 72 / 25.4,
            "in" or "inch" => number * 72,
            "pt" => number,
            "pc" => number * 12,
            "px" => number * 0.75,
            "" => number == 0 ? 0 : null,
            "km" => number * 72 / 0.0000254,
            "m" => number * 72 / 0.0254,
            _ => null,
        };
    }

    public static double Points(string? text, double otherwise) => Points(text) ?? otherwise;

    /// <summary>A length in English metric units, 12,700 a point.</summary>
    public static long? Emu(string? text) => Points(text) is { } points ? Emu(points) : null;

    public static long Emu(string? text, long otherwise) => Emu(text) ?? otherwise;

    public static long Emu(double points) => (long)Math.Round(points * EmuPerPoint, MidpointRounding.AwayFromZero);

    /// <summary>A length in twentieths of a point.</summary>
    public static int? Twips(string? text) => Points(text) is { } points ? (int)Math.Round(points * 20, MidpointRounding.AwayFromZero) : null;

    /// <summary>A percentage as a share of one: "45%" is 0.45.</summary>
    public static double? Percent(string? text)
    {
        if (text == null)
            return null;
        var span = text.AsSpan().Trim();
        return span.EndsWith("%", StringComparison.Ordinal) && double.TryParse(span[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)
            ? Math.Clamp(number / 100, -1e6, 1e6) : null;
    }

    public static bool IsPercent(string? text) => text != null && text.AsSpan().TrimEnd().EndsWith("%", StringComparison.Ordinal);

    public static double? Number(string? text) =>
        text != null && double.TryParse(text.AsSpan().Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number : null;

    public static int? Whole(string? text) =>
        text != null && int.TryParse(text.AsSpan().Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : null;

    /// <summary>An angle in degrees: "45deg", "0.7rad", "50grad"; a bare number is of tenths of a degree, as gradients of ODF 1.0 to 1.2 have it.</summary>
    public static double? Degrees(string? text, double bare = 0.1)
    {
        if (text == null)
            return null;
        var span = text.AsSpan().Trim();
        var (unit, factor) = span.EndsWith("deg", StringComparison.Ordinal) ? (3, 1.0)
            : span.EndsWith("grad", StringComparison.Ordinal) ? (4, 0.9)
            : span.EndsWith("rad", StringComparison.Ordinal) ? (3, 180 / Math.PI)
            : (0, bare);
        return double.TryParse(span[..^unit], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number * factor : null;
    }

    /// <summary>A color "#rrggbb" as Office writes it, "RRGGBB"; null for what is none ("transparent").</summary>
    public static string? Color(string? text)
    {
        if (text == null)
            return null;
        var span = text.AsSpan().Trim();
        if (span.Length == 7 && span[0] == '#' && int.TryParse(span[1..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
            return span[1..].ToString().ToUpperInvariant();
        if (span.Length == 4 && span[0] == '#' && int.TryParse(span[1..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
            return string.Concat(span[1], span[1], span[2], span[2], span[3], span[3]).ToUpperInvariant();
        return span switch
        {
            "black" => "000000", "white" => "FFFFFF", "red" => "FF0000", "green" => "008000", "blue" => "0000FF", "yellow" => "FFFF00", "gray" or "grey" => "808080",
            "silver" => "C0C0C0", "maroon" => "800000", "navy" => "000080", "teal" => "008080", "olive" => "808000", "purple" => "800080", "fuchsia" or "magenta" => "FF00FF",
            "lime" => "00FF00", "aqua" or "cyan" => "00FFFF", "orange" => "FFA500",
            _ => null,
        };
    }

    public static bool? Boolean(string? text) => text switch { "true" => true, "false" => false, _ => null };

    /// <summary>A number as OpenDocument writes one, with no more digits than say something.</summary>
    public static string Text(double number, int digits = 5) => (Math.Round(number, digits) + 0.0).ToString("0." + new string('#', digits), CultureInfo.InvariantCulture);

    public static string Centimeters(double points) => Text(points * 2.54 / 72, 4) + "cm";
    public static string Centimeters(long emu) => Text(emu / 360000.0, 4) + "cm";
    public static string PointText(double points) => Text(points, 3) + "pt";
    public static string PercentText(double share) => Text(share * 100, 3) + "%";

    /// <summary>A duration "PT1H2M3.5S" in seconds.</summary>
    public static double? Seconds(string? text)
    {
        if (text == null)
            return null;
        var span = text.AsSpan().Trim();
        if (span.Length == 0)
            return null;
        if (span[0] != 'P')
        {
            // The clock values of SMIL: "2s", "500ms", "1.5".
            var factor = 1.0;
            if (span.EndsWith("ms", StringComparison.Ordinal))
            {
                span = span[..^2];
                factor = 0.001;
            }
            else if (span.EndsWith("s", StringComparison.Ordinal))
                span = span[..^1];
            else if (span.EndsWith("min", StringComparison.Ordinal))
            {
                span = span[..^3];
                factor = 60;
            }
            return double.TryParse(span, NumberStyles.Float, CultureInfo.InvariantCulture, out var clock) && double.IsFinite(clock) ? clock * factor : null;
        }
        var (sum, start, time) = (0.0, 1, false);
        for (var i = 1; i < span.Length; i++)
        {
            if (span[i] == 'T')
            {
                (time, start) = (true, i + 1);
                continue;
            }
            if (span[i] is >= '0' and <= '9' or '.' or ',')
                continue;
            if (!double.TryParse(span[start..i].ToString().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var part))
                return null;
            sum += part * span[i] switch { 'D' => 86400, 'H' => 3600, 'M' => time ? 60 : 2592000, 'S' => 1, 'Y' => 31536000, _ => 0 };
            start = i + 1;
        }
        return double.IsFinite(sum) ? sum : null;
    }
}
