namespace FreeSlate.Xlsx.Formats;

/// <summary>What a piece of a format code is.</summary>
enum TokenKind : byte
{
    /// <summary>Characters shown as they are.</summary>
    Literal,
    /// <summary>The currency sign of the user's country: a dollar sign without quotes.</summary>
    Currency,
    /// <summary>_x: a blank as wide as the character x.</summary>
    Blank,
    /// <summary>*x: the character x, repeated until the cell is full.</summary>
    Fill,
    /// <summary>0: a digit, a zero where the number has none.</summary>
    Zero,
    /// <summary>#: a digit, nothing where the number has none.</summary>
    Hash,
    /// <summary>?: a digit, a blank where the number has none.</summary>
    Question,
    Point,
    Comma,
    Percent,
    Slash,
    /// <summary>E+ or E-.</summary>
    Exponent,
    /// <summary>@: the cell's text.</summary>
    At,
    General,
    Year,
    Month,
    Day,
    Hour,
    Minute,
    Second,
    /// <summary>The decimal separator and the digits of a second's fraction (.00).</summary>
    SubSecond,
    /// <summary>[h], [m], [s]: hours, minutes or seconds counted on beyond a day, an hour, a minute.</summary>
    ElapsedHours,
    ElapsedMinutes,
    ElapsedSeconds,
    /// <summary>AM/PM, A/P or 上午/下午, in the letters the code wrote it with.</summary>
    AmPm,
    /// <summary>g: the era's letter, sign or name in Japan's calendar, empty in all others.</summary>
    Era,
    /// <summary>e: the year of the era in Japan, elsewhere the year in four digits.</summary>
    EraYear,
    /// <summary>b: the year of the Buddhist era.</summary>
    Buddhist,
    /// <summary>What a date code's slash shows: the date separator of the user's country.</summary>
    DateSeparator,
    /// <summary>What a date code's colon shows: the time separator of the user's country.</summary>
    TimeSeparator,
    /// <summary>B1 and B2 at a code's beginning: B2 counts days in the calendar of the Hijra where no tag stands before it.</summary>
    CalendarSwitch,
    /// <summary>m before the rule has said whether it is a month or minutes.</summary>
    MonthOrMinute,
}

/// <summary>What a comma or a digit of a number section does.</summary>
enum TokenRole : byte
{
    None,
    /// <summary>A digit of the whole part; of a fraction's whole number.</summary>
    Integer,
    Decimal,
    ExponentDigit,
    Numerator,
    Denominator,
    /// <summary>A digit that is part of a fraction's fixed denominator (?/8).</summary>
    FixedDenominator,
    /// <summary>A digit behind a fraction: it has nothing to show but a zero or a blank.</summary>
    Trailing,
    /// <summary>A comma between digits: thousands are grouped; it shows nothing itself.</summary>
    Grouping,
    /// <summary>A comma behind the digits: the number is shown in thousands.</summary>
    Scaling,
    /// <summary>A comma that neither groups nor scales and shows nothing.</summary>
    Dropped,
    /// <summary>A point after the first: it shows the decimal separator once more.</summary>
    ExtraPoint,
    /// <summary>
    /// A digit behind a point behind the exponent: the exponent has no decimals, so it shows a zero, a blank or nothing
    /// (measured: "0E+0,0" shows 1234567 as "1E+6,0", "0E+0,?" as "1E+6, ").
    /// </summary>
    ExponentDecimal,
}

struct FormatToken
{
    public TokenKind Kind;
    public TokenRole Role;

    /// <summary>The letters of a date token, the digits of a second's fraction, the place of a digit among those of its part (from the left).</summary>
    public int Count;

    /// <summary>A literal's characters, the character of a blank or a fill, AM/PM as written.</summary>
    public string? Text;

    /// <summary>The token as the code wrote it.</summary>
    public string Raw;

    public readonly bool IsDigit => Kind is TokenKind.Zero or TokenKind.Hash or TokenKind.Question;

    public readonly bool IsDate => Kind is >= TokenKind.Year and <= TokenKind.Buddhist or TokenKind.MonthOrMinute;
}

enum SectionKind : byte
{
    Number,
    Date,
    General,
    Text,
}

enum ConditionOperator : byte
{
    None,
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
    Equal,
    NotEqual,
}

/// <summary>One of a format's sections (the code between semicolons), read into its pieces.</summary>
sealed class FormatSection
{
    public FormatToken[] Tokens = [];

    string? blanks;

    /// <summary>The characters in whose widths the section leaves room (_x), one after the other.</summary>
    public string Blanks => blanks ??= string.Concat(Tokens.Where(t => t.Kind == TokenKind.Blank).Select(t => t.Text));
    public SectionKind Kind;

    /// <summary>
    /// Whether the section shows a date or a time to what tells formats of dates from others: an hour of half a day alone
    /// and a year of the Buddhist era alone are none (measured with the error check for misleading formats: h AM/PM and b
    /// are no date, h, h:mm AM/PM, dd AM/PM and e are).
    /// </summary>
    public bool ShowsDate
    {
        get
        {
            foreach (var token in Tokens)
            {
                if (token.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Minute or TokenKind.Second or TokenKind.ElapsedHours or TokenKind.ElapsedMinutes
                        or TokenKind.ElapsedSeconds or TokenKind.Era or TokenKind.EraYear || token.Kind == TokenKind.Hour && !TwelveHours)
                    return true;
            }
            return false;
        }
    }

    /// <summary>
    /// Whether the section shows a day, a month or a year, not a time alone: macros get the number of such a cell as a date (measured: not of one that shows a
    /// year of an era or of the Buddhist calendar, nor a day by the letters of East Asia).
    /// </summary>
    public bool ShowsDay => Array.Exists(Tokens, t => t.Kind is TokenKind.Year or TokenKind.Month || t.Kind == TokenKind.Day && t.Raw[0] is not ('a' or 'A'));

    /// <summary>The color's number among the 56 of a workbook's palette; 0 for none.</summary>
    public int Color;

    /// <summary>The code names the color by its number ([Color3]) and not by its name ([Red]).</summary>
    public bool ColorNumbered;

    public ConditionOperator Operator;
    public double Operand;

    /// <summary>The language of [$-409], its low sixteen bits; 0 for none.</summary>
    public int Language;

    /// <summary>The language of a tag that names no currency beside it, which is that of the whole section to other programs than Excel.</summary>
    public int OwnLanguage;

    /// <summary>How many tags of a currency or a language ([$€], [$-409]) the section has: Excel takes one, and opens no workbook with a second one (measured); other programs write several.</summary>
    public int Tags;

    /// <summary>
    /// The calendar and the digits the tag names besides ([$-107041E]: 7 counts the years of Buddha; [$-D000000]: D writes
    /// Thai digits); 0 for none. The highest bit of the calendar's byte does nothing (measured).
    /// </summary>
    public int Calendar, Digits;

    /// <summary>
    /// B2 at the code's beginning: days are counted in the calendar of the Hijra, unless a tag names another or stands
    /// before it (measured: "B2[$-409]d/m/yyyy" does, "[$-409]B2d/m/yyyy" does not).
    /// </summary>
    public bool Hijri;

    /// <summary>The calendar the section shows dates in; 0 and 1 are the common one.</summary>
    public int CalendarInUse => Calendar != 0 || !Hijri ? Calendar : Calendars.Hijri;

    /// <summary>The digit of [DBNum1] to [DBNum4], which writes numbers in the East Asian ways; 0 without one.</summary>
    public int Spelling;

    /// <summary>[$-ja-JP-x-gannen]: the first year of a Japanese era is written 元, not 1.</summary>
    public bool FirstYearNamed;

    /// <summary>[$-F800] and [$-F400]: the section shows the system's long date or its time, whatever else it says.</summary>
    public bool SystemDate, SystemTime;

    // Number sections.
    public int Percents, Scaling, IntegerDigits, DecimalDigits, ExponentDigits, NumeratorDigits, DenominatorDigits;
    public bool Grouping, Scientific, Fraction, HasPoint;

    /// <summary>A fraction's denominator where the code names it (?/8); 0 where the code leaves it to the number.</summary>
    public int FixedDenominator;

    /// <summary>
    /// The characters of a denominator the code names, and the zeros it begins with: the denominator shows that many
    /// characters fewer at its end, blanks in their place where the numerator has question marks (measured: "# ?/0123"
    /// shows 3/4 as " 92/012 ", "# #/08" as "6/0").
    /// </summary>
    public int FixedLength, FixedZeros;

    /// <summary>
    /// Where the parts of a fraction begin among the tokens: what joins the whole number to the numerator (the blank
    /// of "# ?/?"; where the numerator begins for a fraction alone), the numerator, the token behind the denominator,
    /// and the token behind the last digit after it.
    /// </summary>
    public int JointFrom = -1, NumeratorFrom = -1, DenominatorTo = -1, TrailingTo = -1;

    /// <summary>The last place of a fraction's whole number and the first of its numerator: they decide what stands between the two.</summary>
    public TokenKind LastIntegerKind, FirstNumeratorKind;

    /// <summary>
    /// A whole number without a fraction: a zero among the numerator's places shows the fraction as 0/1; else a
    /// question mark in the whole number's last place, the numerator or the denominator leaves blanks in the
    /// fraction's place, and number signs leave nothing. A question mark among the digits behind the denominator
    /// leaves blanks for what stands from the denominator to them.
    /// </summary>
    public bool NumeratorZero, FractionBlanks, TrailingBlanks;

    /// <summary>A question mark among a fraction's numerator places.</summary>
    public bool NumeratorQuestion;

    /// <summary>Whether the section has places for digits: one without shows no number.</summary>
    public bool HasDigits;

    // Date sections.
    public bool TwelveHours, ElapsedOnly, HasElapsed;

    /// <summary>The digits of a second's fraction the section shows: the time is rounded to them.</summary>
    public int SubSeconds;

    public bool HasCondition => Operator != ConditionOperator.None;

    public bool Matches(double value) => Operator switch
    {
        ConditionOperator.Less => value < Operand,
        ConditionOperator.LessOrEqual => value <= Operand,
        ConditionOperator.Greater => value > Operand,
        ConditionOperator.GreaterOrEqual => value >= Operand,
        ConditionOperator.Equal => value == Operand,
        ConditionOperator.NotEqual => value != Operand,
        _ => true,
    };

    /// <summary>Whether the condition takes negative numbers only: such a section shows them without a minus sign.</summary>
    public bool OnlyNegative => Operator switch
    {
        ConditionOperator.Less => Operand <= 0,
        ConditionOperator.LessOrEqual or ConditionOperator.Equal => Operand < 0,
        _ => false,
    };

    /// <summary>The section General stands for where a format has none of its own.</summary>
    public static readonly FormatSection GeneralSection = new()
    {
        Kind = SectionKind.General,
        Tokens = [new FormatToken { Kind = TokenKind.General, Raw = "General" }],
    };
}

/// <summary>
/// A notation format codes are written in: that of files (English) or that of a user's language, which has its own
/// letters for days and years, its own separators and its own words ("TT.MM.JJJJ", "#.##0,00", "Standard", "[Rot]").
/// </summary>
sealed class Notation(char decimalSeparator, char groupSeparator, char dateSeparator, Language language, string currency, char timeSeparator = ':')
{
    public readonly char Decimal = decimalSeparator, Group = groupSeparator;

    /// <summary>
    /// Whether thousands are grouped by a blank that does not break: users type the one of their keyboard, which counts
    /// for it where it can (see <see cref="FormatLexer"/>).
    /// </summary>
    public readonly bool BlankGroups = Culture.IsBlank(groupSeparator);

    /// <summary>What a date code writes between the parts of a date, and between hours and minutes.</summary>
    public readonly char DateSeparator = dateSeparator, TimeSeparator = timeSeparator;

    /// <summary>What the notation calls the general format, and all words it reads for it.</summary>
    public readonly string General = language.Generals[0];

    readonly string[] generals = language.Generals;

    /// <summary>How many characters at the beginning of a code are the word for the general format; 0 where it begins with none.</summary>
    public int GeneralAt(ReadOnlySpan<char> code)
    {
        foreach (var word in generals)
        {
            if (code.StartsWith(word, StringComparison.OrdinalIgnoreCase))
                return word.Length;
        }
        return 0;
    }

    /// <summary>Whether one of the words for the general format begins with a letter.</summary>
    public bool BeginsGeneral(char c)
    {
        foreach (var word in generals)
        {
            if (char.ToLowerInvariant(word[0]) == char.ToLowerInvariant(c))
                return true;
        }
        return false;
    }

    /// <summary>The names of the eight colors with names, in the palette's order: black, white, red, green, blue, yellow, magenta, cyan.</summary>
    public readonly string[] Colors = language.Colors;

    /// <summary>The word before a color's number: [Color12].</summary>
    public readonly string ColorWord = language.ColorWord;

    /// <summary>The letters of the date tokens, in lower case.</summary>
    public readonly char Year = Letter(language, 0), Month = Letter(language, 1), Day = Letter(language, 2),
        Hour = Letter(language, 3), Minute = Letter(language, 4), Second = Letter(language, 5);

    static char Letter(Language language, int place) => char.ToLowerInvariant(language.DateLetters[place]);

    /// <summary>Whether a character is a letter of the notation's dates, in either case.</summary>
    public bool IsDateLetter(char c)
    {
        c = char.ToLowerInvariant(c);
        return c == Year || c == Month || c == Day || c == Hour || c == Minute || c == Second;
    }

    /// <summary>Whether a capital letter is the month and the small one minutes (German M and m); where not, the letter's place decides.</summary>
    public readonly bool MonthIsUpper = char.IsUpper(language.DateLetters[1]);

    /// <summary>The currency sign that stands without quotes.</summary>
    public readonly string Currency = currency;

    /// <summary>
    /// The notation an American Excel shows and takes: a dollar sign without quotes is the currency sign and stands for
    /// the user's currency, as the euro sign does in the German notation.
    /// </summary>
    public static readonly Notation English = new('.', ',', '/', Language.English, "$");

    /// <summary>The notation of files: the English words and separators, and no currency sign of its own: a dollar sign is a dollar sign.</summary>
    public static readonly Notation File = new('.', ',', '/', Language.English, "");

    public bool IsEnglish => ReferenceEquals(this, English);
}
