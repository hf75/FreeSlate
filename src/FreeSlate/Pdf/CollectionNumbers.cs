using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // A numeric collection cell can distinguish two decimal tokens that round
    // to the same double. Carry exceptional digits on the original boxed value.
    // The usual rendering paths keep their ordinary double arithmetic.
    static string CanonicalDecimal(string text)
    {
        bool negative = text.StartsWith('-');
        int first = negative || text.StartsWith('+') ? 1 : 0;
        int point = text.IndexOf('.');
        if (point == -1) point = text.Length;
        while (first < point && text[first] == '0') first++;
        string integer = first == point ? "0" : text[first..point];
        int end = text.Length;
        while (end > point+1 && text[end-1]=='0') end--;
        string fraction = end > point+1 ? text[point..end] : "";
        return (negative && (integer != "0" || fraction.Length > 0) ? "-" : "")+integer+fraction;
    }

    static void PreserveReal(object value,ReadOnlySpan<byte> token,bool integral)
    {
        if (token.Length >= 16 && Lexer.DecimalSyntax(token))
        {
            string digits = CanonicalDecimal(Encoding.ASCII.GetString(token));
            if (digits != NumberText((double)value))
            {
                numbers.Add(value,new(null,digits));
                return;
            }
        }
        if (integral) numbers.Add(value,IntegralReal);
    }

    internal static object ParseCollectionNumber(string text)
    {
        if (text.Length is 0 or > 1024) throw new FormatException("Invalid PDF number.");
        var bytes = Encoding.UTF8.GetBytes(text);
        if (!Lexer.DecimalSyntax(bytes) ||
            !double.TryParse(text,NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture,out double n) || !double.IsFinite(n))
            throw new FormatException("Invalid PDF number.");
        object value = n;
        if (text.Contains('.')) PreserveReal(value,bytes,n == Math.Truncate(n));
        else if (Math.Abs(n) >= 9007199254740992d) RegisterWideInteger(value,bytes);
        return value;
    }

    internal static string NumericText(object value)
    {
        if (numbers.TryGetValue(value,out var kind))
        {
            if (kind.Integer is { } exact) return exact.ToString(CultureInfo.InvariantCulture);
            if (kind.Digits != null) return kind.Digits;
        }
        return NumberText((double)value);
    }

    // Only needed on a floating-point tie. Inputs have canonical signs, no
    // redundant leading zeroes, no trailing fractional zeroes and no exponent.
    internal static int CompareDigits(string left,string right)
    {
        if (left == right) return 0;
        bool first = left[0]=='-', second = right[0]=='-';
        if (first != second) return first ? -1 : 1;
        static int Width(string s) => s.IndexOf('.') is int n && n>=0 ? n : s.Length;
        int cmp = Width(left).CompareTo(Width(right));
        if (cmp == 0) cmp = string.CompareOrdinal(left,right);
        return first ? -cmp : cmp;
    }
}
