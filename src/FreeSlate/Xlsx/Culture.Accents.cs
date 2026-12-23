using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

public sealed partial class Culture
{
    /// <summary>
    /// What an accent weighs where texts are the same without their accents (U+0300 to U+0362), as Windows and so Excel have
    /// it: á before à, â, ä, ă, ā, ã, å and ą. Measured against sums of the first two, whose weights are 12 and 13: å is as
    /// heavy as an a with two acute accents. Weights beyond 108 are known by their order only, but for the last three.
    /// </summary>
    static ReadOnlySpan<byte> AccentWeights =>
    [
        13, 12, 16, 23, 21, 62, 19, 14, 17, 63, 24, 27, 18, 3, 65, 66,
        67, 68, 69, 70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82,
        83, 84, 85, 86, 87, 88, 89, 26, 25, 90, 91, 92, 93, 94, 95, 96,
        97, 98, 99, 100, 101, 28, 28, 29, 30, 103, 104, 105, 106, 107, 108, 109,
        13, 12, 141, 70, 29, 144, 110, 111, 112, 92, 93, 94, 95, 96, 97, 0,
        84, 85, 86, 87, 88, 89, 90, 91, 30, 31, 32, 33, 40, 20, 21, 21,
        23, 68, 39,
    ];

    /// <summary>The same for the marks of Arabic (U+064B to U+065F), known by their order; the hamza and madda of a letter are among them.</summary>
    static ReadOnlySpan<byte> ArabicMarkWeights => [10, 11, 12, 13, 14, 15, 17, 16, 8, 6, 4, 2, 3, 9, 19, 20, 21, 22, 23, 24, 5];

    /// <summary>What two letters are compared by: neither their case nor accents, kinds of kana and widths.</summary>
    const CompareOptions LettersAlone = CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace | CompareOptions.IgnoreKanaType | CompareOptions.IgnoreWidth;

    /// <summary>The language of a region, the part of its name before the first hyphen.</summary>
    static ReadOnlySpan<char> LanguageOf(CompareInfo region) => region.Name.AsSpan() is var name && name.IndexOf('-') is var end && end >= 0 ? name[..end] : name;

    /// <summary>
    /// Whether æ is a letter of the region's alphabet and þ another, and not "ae" and "th" as everywhere else (measured in
    /// all regions Windows knows): æ is one in Danish, Norwegian, Greenlandic, Icelandic and the languages of the Sami, þ in
    /// Icelandic.
    /// </summary>
    internal static (bool Ash, bool Thorn) OwnLetters(CompareInfo region) => LanguageOf(region) switch
    {
        "da" or "kl" or "nb" or "nn" or "no" or "se" or "sma" or "smj" or "smn" or "sms" => (true, false),
        "is" => (true, true),
        _ => (false, false),
    };

    /// <summary>
    /// The order of two texts by the alphabet of a region, then by their accents, then by the forms of their letters; the
    /// case of letters does not count. The alphabets are the system's, which are nearly Windows' own; what differs was
    /// measured in all regions.
    /// </summary>
    static int ByAlphabet(CompareInfo region, string a, string b)
    {
        var alphabet = Alphabet(region);
        if (Ascii.IsValid(a) && Ascii.IsValid(b))
            return alphabet.Compare(a, b, CompareOptions.IgnoreCase);
        (a, b) = (Composed(a), Composed(b));
        if (string.Equals(a, b, StringComparison.Ordinal))
            return 0;
        var (first, second) = (Bare(region, a), Bare(region, b));
        var order = ByScripts(alphabet, a, b, first, second);
        if (order == 0)
            order = alphabet.Compare(first, second, LettersAlone);
        if (order == 0)
            order = ByAccents(region, a, b);
        if (order == 0)
            order = ByForms(a, b);
        return order != 0 ? order : alphabet.Compare(first, second, CompareOptions.IgnoreCase);
    }

    /// <summary>
    /// The alphabet a region's words are ordered by: the system gives some languages one of their own that Windows orders as
    /// all others, Afar, Galician and Marathi among them, and some none that have their neighbours' at Windows.
    /// </summary>
    static CompareInfo Alphabet(CompareInfo region) => LanguageOf(region) switch
    {
        "aa" or "ceb" or "cu" or "dsb" or "ee" or "fil" or "fo" or "gl" or "ig" or "kok" or "lkt" or "mr" or "nso" or "om" or "ssy" or "tn" or "to" or "uz" or "vo" or "wo" => CultureInfo.InvariantCulture.CompareInfo,
        "bs" or "sr" => AlphabetOf("hr-HR", region),
        "kl" => AlphabetOf("da-DK", region),
        "sma" or "smj" or "sms" => AlphabetOf("se-NO", region),
        _ => region,
    };

    static CompareInfo AlphabetOf(string neighbour, CompareInfo region)
    {
        try
        {
            return CultureInfo.GetCultureInfo(neighbour).CompareInfo;
        }
        catch (CultureNotFoundException)
        {
            return region;
        }
    }

    /// <summary>
    /// A text with letters in the place of those that the system has elsewhere in the alphabet than Windows, character by
    /// character: ı is an i with an accent but in Turkish and Azerbaijani, й an и but where Russian and its neighbours write
    /// it, ô no letter of its own in Swedish; the letters of Arabic and the kana have an order of their own
    /// (<see cref="Arabic"/>, <see cref="Kana"/>), and a sign made of letters is its first (<see cref="SignLetter"/>).
    /// </summary>
    static string Bare(CompareInfo region, string text)
    {
        char[]? bare = null;
        var before = '\0';
        var writesAa = LanguageOf(region) is "da" or "kl" or "nb" or "nn" or "no";
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (writesAa && c is 'a' or 'A' && i + 1 < text.Length)
            {
                if (IsAa(text, i))
                {
                    // The soft hyphen counts for nothing.
                    bare ??= text.ToCharArray();
                    (bare[i], bare[++i]) = ('å', '\u00AD');
                }
                else if (IsAa(text, i + 1) || text[i + 1] is >= 'À' and < '\u2000' and var next && char.ToLowerInvariant(next.ToString().Normalize(NormalizationForm.FormD)[0]) == 'a')
                {
                    // To the system aá is that letter too; the wide a is an a that joins with none.
                    (bare ??= text.ToCharArray())[i] = 'ａ';
                }
            }
            if (IsMark(c))
            {
                // What voices a narrow kana is a letter to the system.
                if (c >= '\uFF9E')
                    (bare ??= text.ToCharArray())[i] = '\u00AD';
                continue;
            }
            var letter = c switch
            {
                < '\u0080' => c,
                >= '\u0621' and <= '\u06FF' => ArabicLetter(region, c),
                >= '\u3041' and <= '\u30FF' or >= '\u31F0' and <= '\u31FF' or >= '\uFF66' and <= '\uFF9F' => Kana(region, c, before),
                < '\u0180' or 'й' or 'Й' or >= '\u05DA' and <= '\u05E5' => BareLetter(region, c),
                // The vowels of Thai that are written before their consonants come before all of them but in Thailand, where
                // the system has them as Windows does: letters of Sinhala stand for them, the last before Thai to the system.
                >= 'เ' and <= 'ไ' when LanguageOf(region) is not "th" => (char)('ක' + (c - 'เ')),
                '々' => Repeated(region, before),
                >= '\u2100' and <= '\u33FF' => SignLetter(region, c),
                _ => c,
            };
            before = letter;
            if (letter == c)
                continue;
            (bare ??= text.ToCharArray())[i] = letter;
            // Marks behind it would make another letter of the new one; the accents are compared by themselves.
            while (i + 1 < text.Length && IsMark(text[i + 1]))
                bare[++i] = '\u00AD';
        }
        return bare == null ? text : new string(bare);
    }

    /// <summary>Whether the way Danish and Norwegian write å without that letter stands at a place: aa, Aa or AA.</summary>
    static bool IsAa(string text, int at) => at + 1 < text.Length && (text[at], text[at + 1]) is ('a' or 'A', 'a') or ('A', 'A');

    static char BareLetter(CompareInfo region, char c)
    {
        var language = LanguageOf(region);
        switch (c)
        {
            case 'ı' when language is not ("tr" or "az"): return 'i';
            case 'й' or 'Й' when language is not ("ba" or "bg" or "kk" or "ky" or "mn" or "ru" or "sah" or "tg" or "tt" or "uk") && !region.Name.StartsWith("uz-Cyrl", StringComparison.Ordinal): return 'и';
            case 'ĸ': return 'k';
            case 'ŀ' or 'Ŀ': return 'l';
            case 'ŉ': return 'n';
            // Letters of their own in the north to the system alone.
            case 'ô' or 'Ô' or 'õ' or 'Õ' when language is "da" or "fi" or "kl" or "nb" or "nn" or "no" or "se" or "sv": return 'o';
            case 'ę' or 'Ę' when language is "da" or "fi" or "kl" or "nb" or "nn" or "no" or "se" or "sv": return 'e';
            case 'ä' or 'Ä' or 'å' or 'Å' when language is "is": return 'a';
            // The final forms of Hebrew are the same letters.
            case 'ך' or 'ם' or 'ן' or 'ף' or 'ץ': return (char)(c + 1);
            default: return c;
        }
    }

    /// <summary>
    /// The order of two texts by their accents alone, letter by letter: the first that differ decide, in French, Occitan and
    /// Wolof the last ("côte" before "coté" there, after it elsewhere: measured in all regions by Power Query's comparers,
    /// which ask Windows as the cells do). A text with a mark whose weight was not measured comes after those without one,
    /// and two such are the system's to order (0).
    /// </summary>
    static int ByAccents(CompareInfo region, string a, string b)
    {
        var (first, second) = (Accents(region, a), Accents(region, b));
        if (first is null || second is null)
            return (first is null).CompareTo(second is null);
        var fromEnd = LanguageOf(region) is "fr" or "oc" or "wo";
        for (var i = 0; i < Math.Max(first.Count, second.Count); i++)
        {
            // Of texts of different length, which the system takes for alike only for a character it passes over, the
            // shorter one goes on without accents.
            var order = At(first, i).CompareTo(At(second, i));
            if (order != 0)
                return order;
        }
        return 0;

        int At(List<int> weights, int i) => i >= weights.Count ? 0 : weights[fromEnd ? weights.Count - 1 - i : i];
    }

    /// <summary>What the accents of each letter of a text weigh together; null where one of them has no measured weight.</summary>
    static List<int>? Accents(CompareInfo region, string text)
    {
        var language = LanguageOf(region);
        var weights = new List<int>(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (IsMark(c))
            {
                if (Accent(c, language is "vi") is not { } accent)
                    return null;
                if (weights.Count > 0)
                    weights[^1] += accent;
                continue;
            }
            switch (c)
            {
                // Danish and Norwegian write å as aa too, and have it right behind.
                case 'a' or 'A' when language is "da" or "kl" or "nb" or "nn" or "no" && IsAa(text, i):
                    weights.Add(25);
                    i++;
                    break;
                // An i with an accent to these languages.
                case 'y' or 'Y' when language is "fy" or "lt" or "lv":
                    weights.Add(language is "fy" ? 20 : 30);
                    break;
                // The mark that repeats a character stands beside it repeated, before the characters of Chinese in Chinese (measured).
                case '々' when i > 0:
                    weights.Add(language is "zh" && text[i - 1] is >= '\u3400' and <= '\u9FFF' ? -1 : 1);
                    break;
                case 'ė' or 'Ė' when language is "lt":
                    weights.Add(30);
                    break;
                // The capital of i in Turkish and Azerbaijani.
                case 'İ' when language is "tr" or "az":
                    weights.Add(0);
                    break;
                // Where ø is a letter of the alphabet, ö is the one with an accent.
                case 'ø' or 'Ø' when OwnLetters(region) is (true, false):
                case < '\u0080':
                    weights.Add(0);
                    break;
                case >= '\u0621' and <= '\u06FF':
                    weights.Add(ArabicAccent(region, c));
                    break;
                default:
                    if (AccentsOf(c, language is "vi") is not { } weight)
                        return null;
                    weights.Add(weight);
                    break;
            }
        }
        return weights;
    }

    /// <summary>What the accents of a letter weigh that is one character with them; null for one that was not measured.</summary>
    static int? AccentsOf(char letter, bool tones)
    {
        // Letters with a stroke, which Unicode does not take apart, the i without its dot and its like.
        switch (letter)
        {
            case 'đ' or 'Đ' or 'ħ' or 'Ħ': return 28;
            case 'ł' or 'Ł': return 29;
            case 'ø' or 'Ø': return 31;
            case 'ð' or 'Ð': return 102;
            case 'ı' or 'ĸ': return 2;
            case 'ŀ' or 'Ŀ': return 15;
            case 'ŉ': return 70;
            // A sign made of a letter comes behind that letter with its accents: a, ª, Å, ⓐ, ⒜.
            case 'ª' or 'º': return 3;
            case >= 'Ⓐ' and <= 'ⓩ': return 35;
            case >= '\u2100' and <= '\u33FF' when SignLetter(CultureInfo.InvariantCulture.CompareInfo, letter) != letter: return 40;
            case >= '\u3400' and < '\uA000' or >= '\uAC00' and < '\uE000': return 0;
        }
        var weight = 0;
        foreach (var c in letter.ToString().Normalize(NormalizationForm.FormD))
        {
            if (!IsMark(c))
                continue;
            if (Accent(c, tones) is not { } accent)
                return null;
            weight += accent;
        }
        return weight;
    }

    /// <summary>The weight of a mark by itself; null for one that was not measured. The tones of Vietnamese have their own order there: à ả ã á ạ.</summary>
    static int? Accent(char mark, bool tones) => mark switch
    {
        '\u0309' when tones => 13,
        '\u0303' when tones => 14,
        '\u0301' when tones => 15,
        '\u0323' when tones => 16,
        '\u0300' when tones => 12,
        >= '\u0300' and <= '\u0362' => AccentWeights[mark - '\u0300'],
        >= '\u064B' and <= '\u065F' => ArabicMarkWeights[mark - '\u064B'],
        '\u0670' => 18,
        // What voices a kana.
        '\u3099' or '\uFF9E' => 40,
        '\u309A' or '\uFF9F' => 41,
        _ => null,
    };

    /// <summary>Whether a character belongs to the letter before it.</summary>
    static bool IsMark(char c) => c >= '\u0300' && (c is '\uFF9E' or '\uFF9F' || CharUnicodeInfo.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark);
}
