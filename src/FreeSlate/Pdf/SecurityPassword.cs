using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    // ISO 32000-2, 7.6.4 and Annex D. Do not silently substitute '?' for an
    // unrepresentable password character. Password bytes have no text-string BOM.
    static byte[] LegacyPassword(string value)
    {
        const string accents = "\u02D8\u02C7\u02C6\u02D9\u02DD\u02DB\u02DA\u02DC";
        const string symbols = "\u2022\u2020\u2021\u2026\u2014\u2013\u0192\u2044\u2039\u203A\u2212\u2030\u201E\u201C\u201D\u2018" +
            "\u2019\u201A\u2122\uFB01\uFB02\u0141\u0152\u0160\u0178\u017D\u0131\u0142\u0153\u0161\u017E";
        var padded = new byte[32];
        int n = Math.Min(32, value.Length);
        for (int i = 0; i < n; i++)
        {
            char c = value[i];
            padded[i] = c switch
            {
                <= '\u0017' or >= ' ' and <= '~' or >= '\u00a1' and <= '\u00ac' or >= '\u00ae' and <= '\u00ff' => (byte)c,
                '\u20AC' => 160,
                _ when accents.IndexOf(c) is int a && a >= 0 => (byte)(24 + a),
                _ when symbols.IndexOf(c) is int b && b >= 0 => (byte)(128 + b),
                _ => throw BadPassword()
            };
        }
        Padding.AsSpan(0, 32 - n).CopyTo(padded.AsSpan(n));
        return padded;
    }

    // RFC 4013 sections 2.1-2.5. RFC 3454 uses Unicode 3.2 and treats the
    // password supplied at authentication as a query, not a stored string.
    static byte[] PasswordBytes(string password, int revision)
    {
        // Revision 5 predates the required SASLprep pass.
        var value = revision >= 6 ? PreparePassword(password) : password;
        var bytes = Encoding.UTF8.GetBytes(value);
        if (bytes.Length<=127) return bytes;
        try { return bytes[..127]; }
        finally { CryptographicOperations.ZeroMemory(bytes); }
    }

    internal static bool AssignedInProfile(string text)
    {
        foreach (var rune in text.EnumerateRunes())
            if (ContainsCodePoint(Unassigned32,rune.Value)) return false;
        return true;
    }

    internal static string PreparePassword(string password)
    {
        var mapped = new StringBuilder(password.Length);
        var normalized = new StringBuilder(password.Length);
        void Flush()
        {
            if (mapped.Length == 0) return;
            try { normalized.Append(mapped.ToString().Normalize(NormalizationForm.FormKC)); }
            catch (ArgumentException) { throw BadPassword(); }
            mapped.Clear();
        }
        foreach (Rune rune in password.EnumerateRunes())
        {
            int c = rune.Value;
            // B.1 takes precedence where C.1.2 also lists U+200B.
            if (c is 0xAD or 0x34F or 0x1806 or >= 0x180B and <= 0x180D or >= 0x200B and <= 0x200D or
                0x2060 or >= 0xFE00 and <= 0xFE0F or 0xFEFF) continue;
            if (NonAsciiSpace(c)) { mapped.Append(' '); continue; }
            if (ContainsCodePoint(Unassigned32, c))
            {
                // A code point unassigned in 3.2 must not be folded by a newer
                // platform normalizer or compose with an adjacent character.
                Flush();
                normalized.Append(rune.ToString());
                continue;
            }
            // NormalizationCorrections.txt, the five changes introduced in 4.0.
            mapped.Append(char.ConvertFromUtf32(c switch
            {
                0x2F868 => 0x2136A, 0x2F874 => 0x5F33, 0x2F91F => 0x43AB,
                0x2F95F => 0x7AAE, 0x2F9BF => 0x4D57, _ => c
            }));
        }
        Flush();
        string result = normalized.ToString();
        bool first = true, startsRight = false, endsRight = false, hasRight = false, hasLeft = false;
        foreach (Rune rune in result.EnumerateRunes())
        {
            int c = rune.Value;
            // C.1.2, C.2.1, C.2.2, C.3-C.9. Invalid UTF-16 input appears as
            // U+FFFD in EnumerateRunes and is itself prohibited by C.6.
            if (NonAsciiSpace(c) || (c & 0xFFFF) >= 0xFFFE || c is
                <= 0x1F or >= 0x7F and <= 0x9F or 0x6DD or 0x70F or 0x180E or
                >= 0x200C and <= 0x200F or >= 0x2028 and <= 0x202E or
                >= 0x2060 and <= 0x2063 or >= 0x206A and <= 0x206F or
                0xFEFF or >= 0x1D173 and <= 0x1D17A or >= 0xD800 and <= 0xF8FF or
                >= 0xF0000 or >= 0xFDD0 and <= 0xFDEF or >= 0xFFF9 and <= 0xFFFD or
                >= 0x2FF0 and <= 0x2FFB or 0x340 or 0x341 or 0xE0001 or >= 0xE0020 and <= 0xE007F)
                throw BadPassword();
            endsRight = ContainsCodePoint(Right32, c);
            if (first) startsRight = endsRight;
            first = false;
            hasRight |= endsRight;
            hasLeft |= ContainsCodePoint(Left32, c);
        }
        if (hasRight && (hasLeft || !startsRight || !endsRight)) throw BadPassword();
        return result;
    }

    static bool NonAsciiSpace(int c) => c is 0xA0 or 0x1680 or >= 0x2000 and <= 0x200B or 0x202F or 0x205F or 0x3000;

    static bool ContainsCodePoint(ReadOnlySpan<int> transitions, int value)
    {
        int position = transitions.BinarySearch(value);
        return position >= 0 ? position % 2 == 0 : (~position & 1) != 0;
    }
}
