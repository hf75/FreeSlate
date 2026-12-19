namespace FreeSlate;

/// <summary>Numeric component ordering for xfa:APIVersion values (ISO 32000-1, Table 224).</summary>
public static class PdfRichTextVersion
{
    internal static bool Valid(string? value)
    {
        if (value is not { Length: > 2 and <= 4096 } || value.Any(char.IsWhiteSpace)) return false;
        int split = value.IndexOf(':');
        if (split <= 0) return false;
        bool digit = false;
        foreach (char c in value.AsSpan(split + 1))
        {
            if (char.IsAsciiDigit(c)) digit = true;
            else if (digit && c == '.') digit = false;
            else return false;
        }
        return digit;
    }

    /// <summary>Compare two versions of the same producer. Return false for
    /// malformed strings and different software names. Omitted components
    /// compare as zero. Each component may exceed the native integer range.</summary>
    public static bool TryCompare(string? left, string? right, out int order)
    {
        order = 0;
        if (!Valid(left) || !Valid(right)) return false;
        int split = left!.IndexOf(':');
        if (split != right!.IndexOf(':') || !left.AsSpan(0,split).SequenceEqual(right.AsSpan(0,split))) return false;
        var a = left.AsSpan(split+1);
        var b = right.AsSpan(split+1);
        while (!a.IsEmpty || !b.IsEmpty)
        {
            var x = Next(ref a);
            var y = Next(ref b);
            order = x.Length == y.Length ? Math.Sign(x.SequenceCompareTo(y)) : x.Length.CompareTo(y.Length);
            if (order != 0) break;
        }
        return true;

        static ReadOnlySpan<char> Next(ref ReadOnlySpan<char> input)
        {
            int dot = input.IndexOf('.');
            var part = dot < 0 ? input : input[..dot];
            input = dot < 0 ? [] : input[(dot+1)..];
            return part.TrimStart('0');
        }
    }
}
