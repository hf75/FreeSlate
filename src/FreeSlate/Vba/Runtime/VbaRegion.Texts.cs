using FreeSlate.Xlsx;

namespace FreeSlate.Vba;

sealed partial class VbaRegion
{
    /// <summary>
    /// The order of two texts: by their codes, or, with Option Compare Text, as the user's language orders them, letters in either case
    /// alike.
    /// </summary>
    public int Compare(string a, string b, bool text) => text ? culture.Compare(Narrow(a), Narrow(b)) : string.CompareOrdinal(a, b);

    /// <summary>Whether two texts are the same with Option Compare Text.</summary>
    public bool Same(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        if (System.Text.Ascii.IsValid(a) && System.Text.Ascii.IsValid(b) && a.IndexOf('\0') < 0 && b.IndexOf('\0') < 0)
            return a.Equals(b, StringComparison.OrdinalIgnoreCase);
        return Compare(a.ToString(), b.ToString(), true) == 0;
    }

    /// <summary>
    /// Where a text stands in another from a place on, by the language: the first place where a stretch is the same, which may have more or fewer characters ("SS" is found
    /// in "Straße"); -1 where there is none.
    /// </summary>
    public (int At, int Length) IndexOf(string text, string wanted, int from)
    {
        if (wanted.Length == 0)
            return from <= text.Length ? (from, 0) : (-1, 0);
        for (var i = from; i < text.Length; i++)
        {
            if (LengthAt(text, wanted, i) is var length and > 0)
                return (i, length);
        }
        return (-1, 0);
    }

    /// <summary>Where a text stands last in another; -1 for nowhere.</summary>
    public int LastIndexOf(string text, string wanted)
    {
        for (var i = text.Length - 1; i >= 0; i--)
        {
            if (LengthAt(text, wanted, i) > 0)
                return i;
        }
        return -1;
    }

    /// <summary>How long the stretch from a place on is that is the same as a text; 0 for none.</summary>
    int LengthAt(string text, string wanted, int at)
    {
        var rest = text.AsSpan(at);
        if (rest.Length >= wanted.Length && Same(rest[..wanted.Length], wanted))
            return wanted.Length;
        // Another number of characters only where some stand for two or for none, which no letter without an accent does.
        var plain = wanted.AsSpan().IndexOfAnyExceptInRange('\x01', '\x7F') < 0;
        if (plain && rest[..Math.Min(rest.Length, wanted.Length)].IndexOfAnyExceptInRange('\x01', '\x7F') < 0)
            return 0;
        for (var length = Math.Max(1, wanted.Length / 2); length <= Math.Min(rest.Length, 2 * wanted.Length + 1); length++)
        {
            if (length != wanted.Length && Same(rest[..length], wanted))
                return length;
        }
        return 0;
    }

    /// <summary>The narrow forms of Katakana from U+FF65 on, by the letters they are.</summary>
    const string Katakana = "・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン\u3099\u309A";

    /// <summary>A text as VBA compares it by language, beyond what the cells do: wide letters are narrow ones, Hiragana is Katakana, raised, lowered and circled digits are digits, a voice mark belongs to the letter before it, a character 0 is not there.</summary>
    static string Narrow(string text)
    {
        var at = text.AsSpan().IndexOfAny(Other);
        if (at < 0)
            return text;
        var made = new System.Text.StringBuilder(text, 0, at, text.Length);
        for (; at < text.Length; at++)
        {
            var c = text[at];
            if (c == '\u0130')
                made.Append("i\u0307");
            else if (c != '\0')
                made.Append(c switch { >= '\uFF01' and <= '\uFF5E' => (char)(c - 0xFEE0), '\u3000' => ' ', '\u00B2' => '2', '\u00B3' => '3', '\u00B9' => '1', >= '\u2070' and <= '\u2079' => (char)(c - 0x2040), >= '\u2080' and <= '\u2089' => (char)(c - 0x2050), >= '\u2460' and <= '\u2468' => (char)(c - 0x242F), >= '\u3041' and <= '\u3096' => (char)(c + 0x60), >= '\uFF65' and <= '\uFF9F' => Katakana[c - 0xFF65], '\u309B' => '\u3099', '\u309C' => '\u309A', _ => c });
        }
        return made.ToString();
    }

    /// <summary>What finds texts among others that are the same with Option Compare Text: the keys of a Collection.</summary>
    public IEqualityComparer<string> Alike => alike ??= new AlikeTexts(this);

    AlikeTexts? alike;

    sealed class AlikeTexts(VbaRegion region) : IEqualityComparer<string>
    {
        public bool Equals(string? a, string? b) => ReferenceEquals(a, b) || a != null && b != null && region.Same(a, b);

        /// <summary>
        /// The same for all texts that are the same: it goes by letters without their accents, in one form and one case, and passes over what it does not know for certain to
        /// tell two texts apart.
        /// </summary>
        public int GetHashCode(string text)
        {
            if (!System.Text.Ascii.IsValid(text))
            {
                text = Narrow(text);
                try
                {
                    text = text.Normalize(System.Text.NormalizationForm.FormKD);
                }
                catch (ArgumentException)
                {
                    // Half a pair of surrogates.
                }
            }
            var all = 17u;
            foreach (var c in text)
            {
                switch (c)
                {
                    case '\0':
                        break;
                    case >= 'A' and <= 'Z':
                        Add((char)(c | 0x20));
                        break;
                    case < '\u0080':
                        Add(c);
                        break;
                    case '\u00DF' or '\u1E9E':
                        Add('s');
                        Add('s');
                        break;
                    case '\u00C6' or '\u00E6':
                        Add('a');
                        Add('e');
                        break;
                    case '\u0152' or '\u0153':
                        Add('o');
                        Add('e');
                        break;
                    case '\u00DE' or '\u00FE':
                        Add('t');
                        Add('h');
                        break;
                    case '\u03C2':
                        Add('\u03C3');
                        break;
                    case >= '\u0391' and <= '\u03C9' or >= '\u0400' and <= '\u045F':
                        Add(VbaLetters.Lower(c));
                        break;
                    case >= '\u3041' and <= '\u3096':
                        Add((char)(c + 0x60));
                        break;
                    case >= '\u30A1' and <= '\u30F6' or >= '\u4E00' and <= '\u9FFF':
                        Add(c);
                        break;
                }
            }
            return (int)all;

            void Add(char c) => all = (all ^ c) * 16777619;
        }
    }

    /// <summary>A text as a Dictionary that compares texts looks for it: in small letters, those that stand for two written as two ("œ" is "oe", but "²" is not "2" there).</summary>
    public string Fold(string text)
    {
        text = Lower(text);
        return text.AsSpan().IndexOfAny("ßæœþ") < 0 ? text : text.Replace("ß", "ss", StringComparison.Ordinal).Replace("æ", "ae", StringComparison.Ordinal).Replace("œ", "oe", StringComparison.Ordinal).Replace("þ", "th", StringComparison.Ordinal);
    }

    static readonly System.Buffers.SearchValues<char> Other = System.Buffers.SearchValues.Create(
        [.. "\0\u0130\u309B\u309C\u3000\u00B2\u00B3\u00B9\u2070", .. Enumerable.Range(0x2074, 6).Select(c => (char)c), .. Enumerable.Range(0x2080, 10).Select(c => (char)c), .. Enumerable.Range(0x2460, 9).Select(c => (char)c), .. Enumerable.Range(0xFF01, 0x5E).Select(c => (char)c), .. Enumerable.Range(0x3041, 0x56).Select(c => (char)c), .. Enumerable.Range(0xFF65, 59).Select(c => (char)c)]);

    /// <summary>A text in small letters (LCase), one for one.</summary>
    public string Lower(string text) => VbaLetters.Lower(text);

    /// <summary>A text in capital letters (UCase): "ß" stays, for there is no single letter for it.</summary>
    public string Upper(string text) => VbaLetters.Upper(text);
}
