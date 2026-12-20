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
    /// <summary>AM/PM or A/P, in the letters the code wrote it with.</summary>
    AmPm,
    /// <summary>g: the era's name, empty for the calendar in use.</summary>
    Era,
    /// <summary>e: the year in four digits.</summary>
    EraYear,
    /// <summary>b: the year of the Buddhist era.</summary>
    Buddhist,
    /// <summary>What a date code's slash shows: the date separator of the user's country.</summary>
    DateSeparator,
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
    /// <summary>A digit behind a fraction: it has nothing to show.</summary>
    Trailing,
    /// <summary>A comma between digits: thousands are grouped; it shows nothing itself.</summary>
    Grouping,
    /// <summary>A comma behind the digits: the number is shown in thousands.</summary>
    Scaling,
    /// <summary>A comma that neither groups nor scales and shows nothing.</summary>
    Dropped,
    /// <summary>A point after the first: it shows the decimal separator once more.</summary>
    ExtraPoint,
    /// <summary>What stands between a fraction's whole number and its numerator: the blank of "# ?/?".</summary>
    Joint,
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
    public SectionKind Kind;

    /// <summary>The color's number among the 56 of a workbook's palette; 0 for none.</summary>
    public int Color;

    /// <summary>The code names the color by its number ([Color3]) and not by its name ([Red]).</summary>
    public bool ColorNumbered;

    public ConditionOperator Operator;
    public double Operand;

    /// <summary>The language of [$-409], its low sixteen bits; 0 for none.</summary>
    public int Language;

    /// <summary>[$-F800] and [$-F400]: the section shows the system's long date or its time, whatever else it says.</summary>
    public bool SystemDate, SystemTime;

    // Number sections.
    public int Percents, Scaling, IntegerDigits, DecimalDigits, ExponentDigits, NumeratorDigits, DenominatorDigits;
    public bool Grouping, Scientific, Fraction, HasPoint;

    /// <summary>A fraction's denominator where the code names it (?/8); 0 where the code leaves it to the number.</summary>
    public int FixedDenominator;

    /// <summary>
    /// The places of a fraction's numerator: zeros show a fraction of nothing as 0/1, question marks leave blanks in
    /// its place, number signs leave nothing.
    /// </summary>
    public TokenKind NumeratorStyle;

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
sealed class Notation(char decimalSeparator, char groupSeparator, char dateSeparator, string general, string[] colors, string colorWord,
    char year, char month, char day, char hour, char minute, char second, bool monthIsUpper, string currency)
{
    public readonly char Decimal = decimalSeparator, Group = groupSeparator;

    /// <summary>The character a date code writes for the date separator.</summary>
    public readonly char DateSeparator = dateSeparator;

    public readonly string General = general;

    /// <summary>The names of the eight colors with names, in the palette's order: black, white, red, green, blue, yellow, magenta, cyan.</summary>
    public readonly string[] Colors = colors;

    /// <summary>The word before a color's number: [Color12].</summary>
    public readonly string ColorWord = colorWord;

    /// <summary>The letters of the date tokens, in lower case.</summary>
    public readonly char Year = year, Month = month, Day = day, Hour = hour, Minute = minute, Second = second;

    /// <summary>Whether a capital letter is the month and the small one minutes (German M and m); where not, the letter's place decides.</summary>
    public readonly bool MonthIsUpper = monthIsUpper;

    /// <summary>The currency sign that stands without quotes.</summary>
    public readonly string Currency = currency;

    /// <summary>
    /// The notation an American Excel shows and takes: a dollar sign without quotes is the currency sign and stands for
    /// the user's currency, as the euro sign does in the German notation.
    /// </summary>
    public static readonly Notation English = new('.', ',', '/', "General", ["Black", "White", "Red", "Green", "Blue", "Yellow", "Magenta", "Cyan"], "Color",
        'y', 'm', 'd', 'h', 'm', 's', false, "$");

    /// <summary>The notation of files: the English words and separators, and no currency sign of its own: a dollar sign is a dollar sign.</summary>
    public static readonly Notation File = new('.', ',', '/', "General", English.Colors, "Color", 'y', 'm', 'd', 'h', 'm', 's', false, "");

    public bool IsEnglish => ReferenceEquals(this, English);
}
