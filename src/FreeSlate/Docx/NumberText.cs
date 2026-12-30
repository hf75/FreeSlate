using System.Globalization;
using System.Text;

namespace FreeSlate.Docx;

/// <summary>
/// Numbers as text in Word's number formats (ST_NumberFormat, ISO/IEC 29500 17.18.59; catalog: numbering.definitions,
/// section.pageNumbers, field.evaluation): decimal, roman, letters (repeated after z: aa, bb …), ordinals, English
/// number words, full-width and enclosed digits, Chinese, Japanese and Korean counting, Hebrew, Arabic, Thai, Hindi and
/// Russian letters.
/// </summary>
public static class NumberText
{
    const string ArabicAlpha = "أبتثجحخدذرزسشصضطظعغفقكلمنهوي";
    const string ArabicAbjad = "أبجدهوزحطيكلمنسعفصقرشتثخذضظغ";
    const string Hebrew2 = "אבגדהוזחטיכלמנסעפצקרשת";
    const string ThaiLetters = "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ";
    const string RussianLetters = "абвгдежзиклмнопрстуфхцчшщэюя";
    const string Aiueo = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン";
    const string Iroha = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス";
    const string Ganada = "가나다라마바사아자차카타파하";
    const string Chosung = "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ";
    static readonly string[] KoreanOnes = ["", "하나", "둘", "셋", "넷", "다섯", "여섯", "일곱", "여덟", "아홉"], KoreanTens = ["", "열", "스물", "서른", "마흔", "쉰", "예순", "일흔", "여든", "아흔"];
    static readonly string[] HindiVowels = ["अ", "आ", "इ", "ई", "उ", "ऊ", "ऋ", "ए", "ऐ", "ओ", "औ", "अं", "अः"];
    const string HindiConsonants = "कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह";

    /// <summary>
    /// Number <paramref name="n"/> in a number format; unknown formats are decimal. Words and ordinals follow the
    /// language of the text (<paramref name="language"/>, a tag like de-DE; see <see cref="NumberWords"/>).
    /// </summary>
    public static string Format(int n, string? format, string? language = null) => format switch
    {
        null or "decimal" => Decimal(n),
        "upperRoman" => Roman(n),
        "lowerRoman" => Roman(n).ToLowerInvariant(),
        "upperLetter" => Letters("ABCDEFGHIJKLMNOPQRSTUVWXYZ", n),
        "lowerLetter" => Letters("abcdefghijklmnopqrstuvwxyz", n),
        // Ways of our own names (see Wml.NumberFormat).
        "upperAlphabet" => Alphabet(n),
        "lowerAlphabet" => Alphabet(n).ToLowerInvariant(),
        "ordinal" => NumberWords.Ordinal(n, language),
        "cardinalText" => NumberWords.Cardinal(n, language),
        "ordinalText" => NumberWords.OrdinalText(n, language),
        "hex" => n.ToString("X", CultureInfo.InvariantCulture),
        "chicago" => Chicago(n),
        "decimalZero" => n is >= 0 and < 10 ? "0" + Decimal(n) : Decimal(n),
        // Custom formats of zero-padded numbers ("001, 002, 003, ..." and longer, Word 2010).
        _ when format.StartsWith("decimalZero", StringComparison.Ordinal) && int.TryParse(format.AsSpan(11), out var width) =>
            Decimal(n).PadLeft(width, '0'),
        "decimalFullWidth" or "decimalFullWidth2" => FullWidth(Decimal(n)),
        "decimalHalfWidth" => Decimal(n),
        "decimalEnclosedCircle" or "decimalEnclosedCircleChinese" => Enclosed(n, 0x2460, 20) ?? Decimal(n),
        "decimalEnclosedFullstop" => Enclosed(n, 0x2488, 20) ?? Decimal(n),
        "decimalEnclosedParen" => Enclosed(n, 0x2474, 20) ?? Decimal(n),
        "ideographEnclosedCircle" => Enclosed(n, 0x3220, 10) ?? Decimal(n),
        "numberInDash" => $"- {Decimal(n)} -",
        "none" => "",
        "bullet" => "•",
        "aiueo" => Cycled(Aiueo, n),
        "aiueoFullWidth" => Cycled(Aiueo, n),
        "iroha" or "irohaFullWidth" => Cycled(Iroha, n),
        "ganada" => Cycled(Ganada, n),
        "chosung" => Cycled(Chosung, n),
        "ideographDigital" or "japaneseDigitalTenThousand" or "taiwaneseDigital" or "koreanDigital2" => DigitByDigit(n, "〇一二三四五六七八九"),
        "koreanDigital" => DigitByDigit(n, "영일이삼사오육칠팔구"),
        // Financial numerals with their ten written as one ten (LibreOffice's extras-ooxmlexport/cjklist34: 壹 to 玖,
        // 10 壹拾, 11 壹拾壹, 20 貳拾).
        "ideographLegalTraditional" when n is > 0 and < 100000 => Legal(n, "零壹貳參肆伍陸柒捌玖", "拾佰仟萬"),
        // These by the signs and the examples of ECMA-376, 17.18.59 (壹拾, 壱拾, 십, 열하나, 스물); LibreOffice writes the Chinese and Korean ones alike (measured).
        "chineseLegalSimplified" when n is > 0 and < 100000 => Legal(n, "零壹贰叁肆伍陆柒捌玖", "拾佰仟万"),
        "japaneseLegal" when n is > 0 and < 100000 => Legal(n, " 壱弐参四伍六七八九", "拾百阡萬"),
        "koreanCounting" when n is > 0 and < 100000 => Legal(n, " 일이삼사오육칠팔구", "십백천만", ones: false),
        "koreanLegal" when n is > 0 and < 100 => KoreanTens[n / 10] + KoreanOnes[n % 10],
        "koreanLegal" when n is > 0 and < 100000 => Legal(n, " 일이삼사오육칠팔구", "십백천만", ones: false),
        "japaneseCounting" or "chineseCounting" or "taiwaneseCounting" or "chineseCountingThousand"
            or "taiwaneseCountingThousand" or "japaneseLegal" or "ideographLegalTraditional" or "chineseLegalSimplified"
            or "koreanCounting" or "koreanLegal" when format != "chineseCounting" || n < 100 => Chinese(n),
        // Chinese counting writes numbers from a hundred digit by digit, zero as a white circle (measured with
        // docx/external/powertools/LIR009-zh-CN-chineseCounting: 100 一○○, 2345 二三四五).
        "chineseCounting" => DigitByDigit(n, "○一二三四五六七八九"),
        // The ten heavenly stems, then decimal (LIR010-zh-CN-ideographTraditional: 11 after 癸).
        "ideographTraditional" => n <= 10 ? Cycled("甲乙丙丁戊己庚辛壬癸", n) : Decimal(n),
        "ideographZodiac" => Cycled("子丑寅卯辰巳午未申酉戌亥", n),
        "ideographZodiacTraditional" => Decimal(n),
        "hebrew1" => Hebrew1(n),
        "hebrew2" => Repeated(Hebrew2, n),
        "arabicAlpha" => Repeated(ArabicAlpha, n),
        "arabicAbjad" => Repeated(ArabicAbjad, n),
        "thaiLetters" => Repeated(ThaiLetters, n),
        "thaiNumbers" => Digits(n, '๐'),
        "hindiVowels" => HindiVowels[(n - 1 + HindiVowels.Length * 1000) % HindiVowels.Length],
        "hindiConsonants" => Repeated(HindiConsonants, n),
        "hindiNumbers" => Digits(n, '०'),
        "russianLower" => Repeated(RussianLetters, n),
        "russianUpper" => Repeated(RussianLetters.ToUpperInvariant(), n),
        "vietnameseCounting" or "hindiCounting" or "thaiCounting" or "bahtText" or "dollarText" => Decimal(n),
        _ => Decimal(n),
    };

    /// <summary>The number format a field's \* switch names (roman, ROMAN, alphabetic, Arabic, Ordinal …), or null.</summary>
    public static string? FieldFormat(string? name) => name switch
    {
        null => null,
        "roman" => "lowerRoman",
        "Roman" or "ROMAN" => "upperRoman",
        "alphabetic" => "lowerLetter",
        "Alphabetic" or "ALPHABETIC" => "upperLetter",
        _ when name.Equals("Arabic", StringComparison.OrdinalIgnoreCase) => "decimal",
        _ when name.Equals("ArabicDash", StringComparison.OrdinalIgnoreCase) => "numberInDash",
        _ when name.Equals("Ordinal", StringComparison.OrdinalIgnoreCase) => "ordinal",
        _ when name.Equals("CardText", StringComparison.OrdinalIgnoreCase) => "cardinalText",
        _ when name.Equals("OrdText", StringComparison.OrdinalIgnoreCase) => "ordinalText",
        _ when name.Equals("Hex", StringComparison.OrdinalIgnoreCase) => "hex",
        _ when name.Equals("CircleNum", StringComparison.OrdinalIgnoreCase) => "decimalEnclosedCircle",
        _ => null,
    };

    static string Decimal(int n) => n.ToString(CultureInfo.InvariantCulture);

    public static string Roman(int n)
    {
        if (n <= 0)
            return Decimal(n);
        (int Value, string Symbol)[] table = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")];
        var sb = new StringBuilder();
        foreach (var (value, symbol) in table)
        {
            while (n >= value)
            {
                sb.Append(symbol);
                n -= value;
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// A Latin letter, repeated after z (27 → AA) up to thirty times, then once again (781 → A; measured with
    /// docx/external/powertools/LIR003-en-US-upperLetter, LIR019-en-US-lowerLetter: 3500 → 15 × P).
    /// </summary>
    static string Letters(string alphabet, int n) =>
        n <= 0 ? Decimal(n) : new string(alphabet[(n - 1) % alphabet.Length], (n - 1) / alphabet.Length % 30 + 1);

    /// <summary>Latin letters that go on after z as the columns of a sheet do (27 → AA, 28 → AB).</summary>
    static string Alphabet(int n)
    {
        if (n <= 0)
            return Decimal(n);
        var letters = "";
        for (; n > 0; n = (n - 1) / 26)
            letters = (char)('A' + (n - 1) % 26) + letters;
        return letters;
    }

    /// <summary>A letter of an alphabet, repeated after the last one (27 → AA, 28 → BB).</summary>
    static string Repeated(string alphabet, int n)
    {
        if (n <= 0)
            return Decimal(n);
        var letters = Elements(alphabet);
        return string.Concat(Enumerable.Repeat(letters[(n - 1) % letters.Count], (n - 1) / letters.Count + 1));
    }

    /// <summary>A letter of a syllabary, starting over after the last one.</summary>
    static string Cycled(string alphabet, int n)
    {
        if (n <= 0)
            return Decimal(n);
        var letters = Elements(alphabet);
        return letters[(n - 1) % letters.Count];
    }

    static List<string> Elements(string text)
    {
        var list = new List<string>();
        var elements = StringInfo.GetTextElementEnumerator(text);
        while (elements.MoveNext())
            list.Add((string)elements.Current);
        return list;
    }

    static string Digits(int n, char zero) => string.Concat(Decimal(n).Select(c => c is >= '0' and <= '9' ? (char)(zero + (c - '0')) : c));

    static string FullWidth(string digits) => string.Concat(digits.Select(c => c is >= '0' and <= '9' ? (char)('０' + (c - '0')) : c));

    static string DigitByDigit(int n, string digits) => string.Concat(Decimal(n).Select(c => c is >= '0' and <= '9' ? digits[c - '0'] : c));

    static string? Enclosed(int n, int first, int count) => n >= 1 && n <= count ? char.ConvertFromUtf32(first + n - 1) : null;

    /// <summary>*, †, ‡, §, then doubled, tripled … (the Chicago Manual of Style's note marks).</summary>
    static string Chicago(int n)
    {
        if (n <= 0)
            return Decimal(n);
        const string marks = "*†‡§";
        return new string(marks[(n - 1) % 4], (n - 1) / 4 + 1);
    }

    /// <summary>Hebrew numerals: letters add up (א = 1 … ת = 400), 15 and 16 written ט״ו and ט״ז.</summary>
    static string Hebrew1(int n)
    {
        if (n <= 0)
            return Decimal(n);
        (int Value, char Letter)[] table = [(400, 'ת'), (300, 'ש'), (200, 'ר'), (100, 'ק'), (90, 'צ'), (80, 'פ'), (70, 'ע'), (60, 'ס'), (50, 'נ'), (40, 'מ'), (30, 'ל'), (20, 'כ'), (10, 'י'), (9, 'ט'), (8, 'ח'), (7, 'ז'), (6, 'ו'), (5, 'ה'), (4, 'ד'), (3, 'ג'), (2, 'ב'), (1, 'א')];
        var sb = new StringBuilder();
        var rest = n;
        foreach (var (value, letter) in table)
        {
            if (value < 100 && rest is 15 or 16)
            {
                sb.Append(rest == 15 ? "טו" : "טז");
                break;
            }
            while (rest >= value)
            {
                sb.Append(letter);
                rest -= value;
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// A number of 1 to 99999 with a unit (ten, hundred, thousand, ten thousand) behind each digit, as financial numerals write it: one zero for
    /// the zeros between where there is a sign for it, none at the end.
    /// </summary>
    /// <param name="ones">Whether a unit that stands once has the one before it.</param>
    static string Legal(int n, string digits, string units, bool ones = true)
    {
        var text = new System.Text.StringBuilder();
        var zero = false;
        for (var power = 4; power >= 0; power--)
        {
            var digit = n / (int)Math.Pow(10, power) % 10;
            if (digit == 0)
            {
                zero = text.Length > 0;
                continue;
            }
            if (zero && digits[0] != ' ')
                text.Append(digits[0]);
            zero = false;
            if (ones || digit > 1 || power == 0)
                text.Append(digits[digit]);
            if (power > 0)
                text.Append(units[power - 1]);
        }
        return text.ToString();
    }

    /// <summary>Chinese numerals: 一 … 十, 十一, 二十 …, 百 and 千 for larger numbers.</summary>
    static string Chinese(int n)
    {
        const string digits = "〇一二三四五六七八九";
        if (n < 0)
            return Decimal(n);
        if (n < 10)
            return digits[n].ToString();
        if (n < 100)
            return (n / 10 == 1 ? "" : digits[n / 10].ToString()) + "十" + (n % 10 == 0 ? "" : digits[n % 10].ToString());
        if (n < 1000)
        {
            var rest = n % 100;
            return digits[n / 100] + "百" + (rest == 0 ? "" : rest < 10 ? "〇" + digits[rest] : rest < 20 ? "一" + Chinese(rest) : Chinese(rest));
        }
        if (n < 10000)
        {
            var rest = n % 1000;
            // A gap before ten to nineteen writes their ten as 一十 (measured with docx/external/powertools/
            // LIR008-zh-CH-chineseCountingThousand: 1010 一千〇一十).
            return digits[n / 1000] + "千" + (rest == 0 ? "" : rest < 100 ? "〇" + (rest >= 10 && rest < 20 ? "一" : "") + Chinese(rest) : Chinese(rest));
        }
        return Decimal(n);
    }
}
