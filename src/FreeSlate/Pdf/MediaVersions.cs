using System.Numerics;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 13.2.7.4. Components are integer tokens, including positions wider
    // than Int32 and exact source values beyond binary64's integer range.
    internal bool MediaVersion(object? value, bool lower, Action<int> charge, out BigInteger[] parts)
    {
        parts = lower ? [BigInteger.Zero] : [];
        if (value == null) return true;
        if (value is not object?[] items) return false;
        charge(items.Length);
        var digits = new BigInteger[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            var n = Resolve(items[i]);
            if (n is not double number || number < 0 || !IsInteger(n)) return false;
            digits[i] = ExactValue(n);
        }
        parts = digits;
        return true;
    }

    // Empty denotes infinity. Pad a shorter finite version with zeros.
    internal static int CompareMediaVersions(BigInteger[] a, BigInteger[] b)
    {
        if (a.Length == 0 || b.Length == 0) return b.Length.CompareTo(a.Length);
        for (int i = 0; i < Math.Max(a.Length,b.Length); i++)
        {
            int order = (i < a.Length ? a[i] : BigInteger.Zero).CompareTo(i < b.Length ? b[i] : BigInteger.Zero);
            if (order != 0) return order;
        }
        return 0;
    }
}
