using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Calc;

// The functions of single languages: BAHTTEXT writes an amount in Thai words; the other Thai functions, NUMBERSTRING
// and DATESTRING work only where Excel is set up for Thai or Chinese, and answer as measured without that (English
// interface, no East Asian editing language; tests/corpus/xlsx/questions/text/17-thai.txt); USDOLLAR is DOLLAR.
static partial class Functions
{
    static void RegisterThai()
    {
        Set("BAHTTEXT", static (ref Args a) => BahtText(a.Number(0)));
        // Measured: #VALUE! for any value, a number, a text, an empty cell; an error given is the result.
        foreach (var name in (string[])["THAIDIGIT", "ISTHAIDIGIT", "THAIDAYOFWEEK", "THAIMONTHOFYEAR", "THAINUMSOUND",
                     "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "ROUNDBAHTDOWN", "ROUNDBAHTUP"])
            Set(name, static (ref Args a) => Value.BadValue);
        // Measured: the arguments are read as numbers ("x" is #VALUE!), and then there is nothing to give (#N/A).
        Set("NUMBERSTRING", static (ref Args a) =>
        {
            a.Number(0);
            a.Number(1);
            return Value.NA;
        });
        Set("DATESTRING", static (ref Args a) =>
        {
            a.Number(0);
            return Value.NA;
        });
        // Measured: USDOLLAR(1234.567) is "1.234,57 €" in German, as DOLLAR writes it, with every rule of its decimals.
        Alias("USDOLLAR", "DOLLAR");
    }

    /// <summary>The Thai words of the digits one to nine, at index 1 to 9.</summary>
    static readonly string[] ThaiDigitWords = ["", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];

    /// <summary>The Thai words of the places within a group of six digits: ones, tens, hundreds, thousands, ten thousands, hundred thousands.</summary>
    static readonly string[] ThaiPlaceWords = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

    /// <summary>
    /// BAHTTEXT: an amount in Thai words, in baht and satang. Measured: the amount is rounded to the satang as ROUND
    /// does, on its fifteen digits (2.675 is 68 satang, 0.995 one baht); what has more digits counts from the fifteenth
    /// on as zeros (2^53 ends in "เก้าสิบ"); a negative amount begins with "ลบ", even where it rounds to nothing.
    /// </summary>
    static string BahtText(double amount)
    {
        var result = new StringBuilder();
        if (amount < 0)
            result.Append("ลบ");
        var hundredths = SatangDigits(Math.Abs(amount));
        var baht = hundredths.Length > 2 ? hundredths[..^2].TrimStart('0') : "";
        var satang = hundredths.Length >= 2 ? hundredths[^2..] : hundredths.PadLeft(2, '0');
        if (baht.Length > 0)
            result.Append(ThaiNumberWords(baht)).Append("บาท");
        else if (satang == "00")
            result.Append("ศูนย์บาท");
        if (satang == "00")
            result.Append("ถ้วน");
        else
            result.Append(ThaiNumberWords(satang.TrimStart('0'))).Append("สตางค์");
        return result.ToString();
    }

    /// <summary>
    /// The digits of an amount in hundredths, rounded half away from zero at the second decimal of the amount's
    /// fifteen significant digits, without leading zeros ("0" for nothing).
    /// </summary>
    static string SatangDigits(double amount)
    {
        if (amount == 0 || !double.IsFinite(amount))
            return "0";
        // d.dddddddddddddd E±x: fifteen digits, the first standing for ten to the power of x.
        var scientific = amount.ToString("E14", CultureInfo.InvariantCulture);
        var digits = scientific[0] + scientific[2..16];
        var exponent = int.Parse(scientific.AsSpan(17), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        // How many of the digits stand before the place of hundredths, counted from the first.
        var kept = exponent + 3;
        if (kept < 0)
            return "0";
        if (kept >= digits.Length)
            return digits + new string('0', kept - digits.Length);
        var up = digits[kept] >= '5';
        var held = kept == 0 ? "0" : digits[..kept];
        if (!up)
            return held.TrimStart('0') is { Length: > 0 } trimmed ? trimmed : "0";
        var chars = held.ToCharArray();
        var i = chars.Length - 1;
        while (i >= 0 && chars[i] == '9')
            chars[i--] = '0';
        if (i >= 0)
        {
            chars[i]++;
            return new string(chars).TrimStart('0');
        }
        return "1" + new string(chars);
    }

    /// <summary>
    /// A whole number in Thai words, from its digits without leading zeros: groups of six digits joined by "ล้าน"
    /// (million), a one at the end being "เอ็ด" behind any higher digit, a one among the tens "สิบ" and a two "ยี่สิบ".
    /// </summary>
    static string ThaiNumberWords(string digits)
    {
        var result = new StringBuilder();
        var first = (digits.Length - 1) % 6 + 1;
        var higher = false;
        for (var start = 0; start < digits.Length;)
        {
            var length = start == 0 ? first : 6;
            for (var i = 0; i < length; i++)
            {
                var digit = digits[start + i] - '0';
                var place = length - 1 - i;
                if (digit == 0)
                    continue;
                if (place == 1)
                    result.Append(digit == 1 ? "" : digit == 2 ? "ยี่" : ThaiDigitWords[digit]).Append(ThaiPlaceWords[1]);
                else if (place == 0)
                    result.Append(digit == 1 && higher ? "เอ็ด" : ThaiDigitWords[digit]);
                else
                    result.Append(ThaiDigitWords[digit]).Append(ThaiPlaceWords[place]);
                higher = true;
            }
            start += length;
            if (start < digits.Length)
                result.Append("ล้าน");
        }
        return result.ToString();
    }
}
