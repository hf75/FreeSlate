using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The signs beyond ASCII that names are made of, as Excel takes them, asked sign by sign: letters of all scripts, whatever stands above the first 65,536 signs (so 😀
/// too), and of what is no letter mainly that which the character sets of East Asia have: → and № may begin a name, ⇄ may only stand in one, « and • neither.
/// </summary>
static class NameSigns
{
    /// <summary>The character sets of Japan, China, Korea and Taiwan.</summary>
    static readonly Lazy<Encoding[]> eastAsian = new(static () => Array.ConvertAll((int[])[932, 936, 949, 950],
        static page => CodePagesEncodingProvider.Instance.GetEncoding(page, new EncoderReplacementFallback(""), DecoderFallback.ReplacementFallback)!));

    static bool IsEastAsian(char sign)
    {
        // Letters of one byte are those of the half as wide forms, which count too.
        foreach (var set in eastAsian.Value)
        {
            if (set.GetByteCount([sign]) > 0)
                return sign is not '\u20AC';
        }
        return false;
    }

    /// <summary>Symbols that came later than those Excel knows (Unicode 5.1 of 2008): ₹, ✅, ❌ and others. Letters added since, of scripts few people write, are let through.</summary>
    static bool IsNewer(char sign) => sign is >= '\u2066' and <= '\u2069' or >= '\u20B6' and <= '\u20CF' or >= '\u2150' and <= '\u2152' or >= '\u2189' and <= '\u218F'
        or >= '\u23E8' and <= '\u23FF' or >= '\u2427' and <= '\u243F' or '\u269E' or '\u269F' or >= '\u26BD' and <= '\u26BF' or >= '\u26C4' and <= '\u2700' or '\u2705' or '\u270A'
        or '\u270B' or '\u2728' or '\u274C' or '\u274E' or >= '\u2753' and <= '\u2755' or '\u2757' or '\u275F' or '\u2760' or >= '\u2795' and <= '\u2797' or '\u27B0' or '\u27BF'
        or '\u27CB' or >= '\u27CD' and <= '\u27CF' or >= '\u2B4D' and <= '\u2B4F' or >= '\u2B55' and <= '\u2BFF';

    /// <summary>Whether a sign may stand in a name.</summary>
    public static bool Holds(char sign) => sign < '\u0100'
        ? sign > '\u00A0' && sign is not ('¢' or '£' or '¥' or '¦' or '©' or '«' or '¬' or '®' or '»')
        : char.GetUnicodeCategory(sign) switch
        {
            UnicodeCategory.OtherNotAssigned => false,
            UnicodeCategory.ConnectorPunctuation or UnicodeCategory.DashPunctuation or UnicodeCategory.OpenPunctuation or UnicodeCategory.ClosePunctuation
                or UnicodeCategory.InitialQuotePunctuation or UnicodeCategory.FinalQuotePunctuation or UnicodeCategory.OtherPunctuation
                => sign is '\u061F' or '\u0F14' or '\u1360' or >= '\u2308' and <= '\u230B' or '\uA92E' || sign is not ('•' or '\u203E' or '\u301C') && IsEastAsian(sign),
            _ => !IsNewer(sign),
        };

    /// <summary>Whether a sign may begin a name.</summary>
    public static bool Begins(char sign) => sign < '\u0100' ? Holds(sign) : char.GetUnicodeCategory(sign) switch
    {
        UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter or UnicodeCategory.OtherLetter or UnicodeCategory.LetterNumber
            or UnicodeCategory.Surrogate => true,
        // Strokes and accents that are letters by their kind only.
        UnicodeCategory.ModifierLetter => sign is not ('\u02B9' or '\u02BA' or '\u02C6' or '\u02C8' or '\u02CC' or '\u02CE' or '\u02CF' or '\u02EC' or '\u0374'),
        // Vowels of Thai stand behind the letter they belong to, and count as letters.
        UnicodeCategory.NonSpacingMark => sign is '\u0E31' or >= '\u0E34' and <= '\u0E3A' or >= '\u0E47' and <= '\u0E4E',
        UnicodeCategory.PrivateUse => sign < '\uF849',
        UnicodeCategory.OtherNotAssigned or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark or UnicodeCategory.Format => false,
        _ => sign is >= '\u2F00' and <= '\u2FFF' || sign is not ('’' or '•' or '\u203E' or '\u2212' or '\u2641' or '\u301C') && IsEastAsian(sign),
    };
}
