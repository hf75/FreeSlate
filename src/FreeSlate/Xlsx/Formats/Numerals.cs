using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// The digits a format code asks for: the highest byte of a tag's number ([$-D000000] writes Thai digits, [$-2000401]
/// Arabic ones) or [DBNum1] to [DBNum3] with a Chinese, Japanese or Korean language. East Asian numerals also write the
/// numbers of the General format and of dates with the words for ten, a hundred, a thousand and ten thousand. All of it
/// measured from Excel 16.
/// </summary>
sealed class Numerals
{
    /// <summary>How the numbers of a date are written that have two digits.</summary>
    enum Dates : byte
    {
        /// <summary>Digit by digit, as all others.</summary>
        Digits,
        /// <summary>In words, a one before the ten left out: 十五.</summary>
        Plain,
        /// <summary>In words, the one with them: 壹拾伍.</summary>
        Full,
    }

    /// <summary>The ten digits.</summary>
    readonly string digits;

    /// <summary>The words for ten, a hundred and a thousand, then for ten thousand, its square and its cube; empty for digits that only stand in for the Arabic ones.</summary>
    readonly string units;

    /// <summary>Whether a one before ten, a hundred and a thousand is left out ("十五"), and whether a gap between digits is told by a zero ("一百○一").</summary>
    readonly bool dropsOne, tellsGaps;

    readonly Dates dates;

    Numerals(string digits, string units = "", Dates dates = Dates.Digits, bool dropsOne = false, bool tellsGaps = false) =>
        (this.digits, this.units, this.dates, this.dropsOne, this.tellsGaps) = (digits, units, dates, dropsOne, tellsGaps);

    const string Wide = "０１２３４５６７８９";

    /// <summary>The digits by the byte that names them, from 2 on; null for the numbers Excel writes Arabic digits for.</summary>
    static readonly Numerals?[] Known =
    [
        null, null,
        new("٠١٢٣٤٥٦٧٨٩"), new("۰۱۲۳۴۵۶۷۸۹"), new("०१२३४५६७८९"), new("০১২৩৪৫৬৭৮৯"), new("੦੧੨੩੪੫੬੭੮੯"), new("૦૧૨૩૪૫૬૭૮૯"), new("୦୧୨୩୪୫୬୭୮୯"),
        // Tamil and Ethiopic have no zero of their own.
        new("0௧௨௩௪௫௬௭௮௯"), new("౦౧౨౩౪౫౬౭౮౯"), new("೦೧೨೩೪೫೬೭೮೯"), new("൦൧൨൩൪൫൬൭൮൯"), new("๐๑๒๓๔๕๖๗๘๙"), new("໐໑໒໓໔໕໖໗໘໙"), new("༠༡༢༣༤༥༦༧༨༩"),
        new("၀၁၂၃၄၅၆၇၈၉"), new("0፩፪፫፬፭፮፯፰፱"), new("០១២៣៤៥៦៧៨៩"), new("᠐᠑᠒᠓᠔᠕᠖᠗᠘᠙"),
        null, null, null, null, null, null, null,
        // Japanese; the Chinese of the mainland; that of Taiwan; Korean with Chinese characters and with its own.
        new("〇一二三四五六七八九", "十百千万億兆", Dates.Plain, dropsOne: true), new("〇壱弐参四伍六七八九", "拾百阡萬億兆", Dates.Full), new(Wide, "十百千万億兆", dropsOne: true),
        new("○一二三四五六七八九", "十百千万亿兆", Dates.Plain, tellsGaps: true), new("零壹贰叁肆伍陆柒捌玖", "拾佰仟万亿兆", Dates.Full, tellsGaps: true), new(Wide, "十百千万亿兆", tellsGaps: true),
        new("○一二三四五六七八九", "十百千萬億兆", Dates.Plain, tellsGaps: true), new("零壹貳參肆伍陸柒捌玖", "拾佰仟萬億兆", Dates.Full, tellsGaps: true), new(Wide, "十百千萬億兆", tellsGaps: true),
        // The signs for six, and in the second kind those for none, three and ten, are those Korea's own standard counts twice.
        new("０一二三四五\uF9D1七八九", "十百千万億兆", Dates.Plain), new("\uF9B2壹\u8CB3\uF96B四伍\uF9D1七八九", "\uF973百阡萬億兆", Dates.Full), new(Wide, "十百千万億兆", dropsOne: true),
        new("영일이삼사오육칠팔구", "십백천만억조", Dates.Plain),
    ];

    /// <summary>Whether a language is written with East Asian numerals by [DBNum1] to [DBNum3]; the first of its three kinds.</summary>
    static int First(int language) => (language & 0x3FF) switch
    {
        0x11 => 0x1B,
        0x04 => language is 0x404 or 0xC04 or 0x1404 or 0x7C04 ? 0x21 : 0x1E,
        0x12 => 0x24,
        _ => 0,
    };

    /// <summary>The language a section's numerals are those of: its tag's, else the user's own.</summary>
    static int Language(FormatSection section, Culture culture) => section.Language != 0 ? section.Language : culture.Region?.Number ?? 0;

    /// <summary>
    /// The digits of a format, given its first section, whose tag counts for all of them (measured: "0;[$-2000000]0"
    /// writes the common digits); null for those. Digits a tag names go before [DBNum1] ("[DBNum1][$-2000804]0").
    /// </summary>
    public static Numerals? Of(FormatSection section, Culture culture) => Script(section, culture) is var script && script < Known.Length ? Known[script] : null;

    /// <summary>The byte that names the digits of a format, given its first section, also where [DBNum1] and its language do; 0 for the common ones.</summary>
    public static int Script(FormatSection section, Culture culture) =>
        section.Digits != 0 ? section.Digits : section.Spelling is >= 1 and <= 3 && First(Language(section, culture)) is var first and > 0 ? first + section.Spelling - 1 : 0;

    /// <summary>The number of [DBNum1] to [DBNum3] that names the same digits as a byte does where a tag names the language; 0 where none does.</summary>
    public static int Spelling(int script, int language) => script is >= 0x1B and < 0x27 && First(language) == script - (script - 0x1B) % 3 ? (script - 0x1B) % 3 + 1 : 0;

    /// <summary>
    /// Whether General writes all digits of a number however large, without an exponent: it does beside [DBNum1] to
    /// [DBNum4], but for the last one with a language (measured).
    /// </summary>
    public static bool WritesAll(FormatSection section) => section.Spelling is >= 1 and <= 3 || section.Spelling == 4 && section.Language == 0;

    /// <summary>An Arabic digit in these numerals.</summary>
    public char Digit(char arabic) => digits[arabic - '0'];

    /// <summary>A number written in Arabic digits, with a separator, decimals and an exponent as General has them: its whole part is spelled, the rest goes digit by digit.</summary>
    public void General(string number, StringBuilder text)
    {
        var end = 0;
        while (end < number.Length && char.IsAsciiDigit(number[end]))
            end++;
        if (units.Length > 0)
            Spell(number.AsSpan(0, end), text);
        else
            end = 0;
        for (; end < number.Length; end++)
            text.Append(char.IsAsciiDigit(number[end]) ? Digit(number[end]) : number[end]);
    }

    /// <summary>
    /// A number of a date or a time, with zeros in front of it up to a count of places. One of two digits is written in
    /// words but by the wide digits (十五, 壹拾伍); a year of four digits goes digit by digit (二○二六). Hours, minutes and
    /// seconds counted on are spelled by all of them ("○一十二" by [hhh]).
    /// </summary>
    public void Date(ReadOnlySpan<char> number, int places, bool counted, StringBuilder text)
    {
        for (var i = number.Length; i < places; i++)
            text.Append(digits[0]);
        if (units.Length > 0 && (counted || dates != Dates.Digits && number.Length <= 2))
        {
            if (!counted && dates == Dates.Plain && number.Length == 2 && number[0] == '1')
            {
                text.Append(units[0]);
                if (number[1] != '0')
                    text.Append(Digit(number[1]));
            }
            else
                Spell(number, text);
            return;
        }
        foreach (var digit in number)
            text.Append(Digit(digit));
    }

    /// <summary>
    /// A whole number in words: 12345 is "一万二千三百四十五". What is beyond four digits of the largest word stands
    /// before it digit by digit (1E+20 is "一○○○○○○○○兆").
    /// </summary>
    void Spell(ReadOnlySpan<char> number, StringBuilder text)
    {
        number = number.TrimStart('0');
        if (number.IsEmpty)
        {
            text.Append(digits[0]);
            return;
        }
        // Groups of four digits: the units, the ten thousands, their square, and all above.
        for (var group = 3; group >= 0; group--)
        {
            var below = group * 4;
            if (number.Length <= below)
                continue;
            var part = group == 3 ? number[..^below] : number[Math.Max(0, number.Length - below - 4)..(number.Length - below)];
            if (!part.ContainsAnyExcept('0'))
                continue;
            if (part.Length > 4)
            {
                foreach (var digit in part)
                    text.Append(Digit(digit));
            }
            else
            {
                // Zeros before a digit of the group are told once, a group of nothing but zeros is not (measured:
                // 100001234 is "一亿一千二百三十四", 90000009 "九千万○九").
                var gap = false;
                for (var i = 0; i < part.Length; i++)
                {
                    if (part[i] == '0')
                    {
                        gap = true;
                        continue;
                    }
                    if (gap && tellsGaps)
                        text.Append(digits[0]);
                    gap = false;
                    var place = part.Length - 1 - i;
                    if (place == 0 || part[i] != '1' || !dropsOne)
                        text.Append(Digit(part[i]));
                    if (place > 0)
                        text.Append(units[place - 1]);
                }
            }
            if (group > 0)
                text.Append(units[group + 2]);
        }
    }
}
