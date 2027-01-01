using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Xlsx.Formats;

/// <summary>A color a number format gives what it shows: [Red], [Color12].</summary>
public readonly struct FormatColor : IEquatable<FormatColor>
{
    internal FormatColor(int index) => Index = index;

    /// <summary>The color's number among the 56 colors of a workbook's palette, from 1; the first eight have names (black, white, red, green, blue, yellow, magenta, cyan).</summary>
    public int Index { get; }

    /// <summary>The color as red, green and blue (0xRRGGBB) in the palette workbooks begin with.</summary>
    public uint Rgb => Styles.Palette.Default[Index + 7];

    public bool Equals(FormatColor other) => Index == other.Index;
    public override bool Equals(object? other) => other is FormatColor color && Equals(color);
    public override int GetHashCode() => Index;
    public override string ToString() => Index <= 8 ? Notation.English.Colors[Index - 1] : "Color" + Index;
}

/// <summary>What a number format makes of a value.</summary>
public readonly struct FormattedValue
{
    readonly FormatSection? section;

    internal FormattedValue(string text, int color = 0, bool date = false, bool overflow = false, int fillAt = -1, string? fill = null, bool general = false, bool bound = false, FormatSection? section = null)
    {
        this.section = section;
        Text = text;
        Color = color == 0 ? null : new FormatColor(color);
        IsDateTime = date;
        Overflow = overflow;
        FillAt = fillAt;
        Fill = fill;
        IsGeneralNumber = general;
        Bound = bound;
    }

    /// <summary>
    /// The text. A character the format repeats to fill the cell (*x) is left out, a blank as wide as a character (_x)
    /// is a blank; for a value the format cannot show (see <see cref="Overflow"/>) the text is "#".
    /// </summary>
    public string Text { get; }

    /// <summary>The color the format's section gives the text; null where it names none.</summary>
    public FormatColor? Color { get; }

    /// <summary>Whether the value was shown as a date or a time.</summary>
    public bool IsDateTime { get; }

    /// <summary>
    /// The format cannot show the value: a negative number or one beyond the year 9999 as a date, a number none of
    /// the format's conditions takes. A cell shows such a value filled with # signs.
    /// </summary>
    public bool Overflow { get; }

    /// <summary>Where in the text the fill character repeats; -1 for a format without one.</summary>
    internal int FillAt { get; }

    internal string? Fill { get; }

    /// <summary>The text is a number as General shows it: a narrow column shows it with fewer digits.</summary>
    internal bool IsGeneralNumber { get; }

    /// <summary>The text has to fit its column: a cell too narrow for it shows # signs instead. Texts flow over the cell's edge and do not.</summary>
    internal bool Bound { get; }

    /// <summary>The characters in whose widths the format leaves room (_x): in the text each is a blank.</summary>
    internal string Blanks => section?.Blanks ?? "";

    public override string ToString() => Text;
}

/// <summary>
/// A number format: the code that says how a cell shows its value ("0.00", "#,##0 €;[Red]-#,##0 €", "dd/mm/yyyy",
/// "[h]:mm:ss", "@"). A code has up to four sections, for positive numbers, negative numbers, zero and text, or
/// sections with conditions of their own; it is written in the notation of files, which is English whatever the
/// user's language (see <see cref="ToLocal"/> for the notation users see). What a format shows follows Excel 16.
/// </summary>
public sealed class NumberFormat
{
    static readonly ConcurrentDictionary<string, NumberFormat> Cache = new(StringComparer.Ordinal);
    static readonly ConcurrentDictionary<(Notation, string), NumberFormat?> LocalCache = new();
    const int CacheLimit = 8192;

    /// <summary>The sections for numbers, three at most, and the one for texts.</summary>
    readonly FormatSection[] numeric;
    readonly FormatSection? text;

    NumberFormat(string code, FormatSection[]? sections)
    {
        Code = code;
        IsValid = sections != null && !Array.Exists(sections, s => s.Tags > 1);
        sections ??= [FormatSection.GeneralSection];
        NamesColors = Array.Exists(sections, s => s.Color != 0);
        // A fourth section is the one for texts; with fewer, the last is where it holds the text's place.
        if (sections.Length == 4 || sections[^1].Kind == SectionKind.Text)
        {
            text = sections[^1];
            numeric = sections[..^1];
        }
        else
            numeric = sections;
        IsDateTime = numeric.Length > 0 && numeric[0].Kind == SectionKind.Date;
        IsGeneral = numeric.Length == 1 && text == null && numeric[0] is { Kind: SectionKind.General, Tokens.Length: 1, Color: 0, HasCondition: false };
        if (numeric.Length == 1 && text == null && numeric[0] is { Kind: SectionKind.General, OwnLanguage: not 0, Tokens.Length: 2, Color: 0, HasCondition: false } only)
            GeneralLanguage = only.OwnLanguage;
        OwnLanguage = Array.Find(sections, s => s.OwnLanguage != 0)?.OwnLanguage ?? 0;
    }

    /// <summary>The language the general format says and nothing else ([$-409]General); 0 for every other format.</summary>
    internal int GeneralLanguage { get; }

    /// <summary>The language the format's first section with one names; 0 for none.</summary>
    internal int OwnLanguage { get; }

    /// <summary>Whether a section of the format names a color for what it shows.</summary>
    internal bool NamesColors { get; }

    /// <summary>The General format: numbers as they are, rounded to what the cell has room for.</summary>
    public static NumberFormat General { get; } = new("General", [FormatSection.GeneralSection]);

    /// <summary>The code in the notation of files.</summary>
    public string Code { get; }

    /// <summary>Whether the code is one Excel takes; a format with another code shows values as General does, unless it is one other programs take.</summary>
    public bool IsValid { get; }

    /// <summary>Whether the format shows numbers as dates or times: its first section is made of days, months, years, hours, minutes or seconds.</summary>
    public bool IsDateTime { get; }

    /// <summary>The section that shows a date, where the format's first one does: what the system's long date and time are shown by.</summary>
    internal FormatSection? SystemSection => numeric.Length > 0 && numeric[0].Kind == SectionKind.Date ? numeric[0] : null;

    /// <summary>The sections for numbers, three at most: a built-in format's with the currency sign it stands for.</summary>
    internal FormatSection[] NumberSections => numeric;

    /// <summary>The section for texts, null where the code has none.</summary>
    internal FormatSection? TextSection => text;

    /// <summary>Whether a section for numbers has a sign of a kind: a percent sign, an exponent, the stroke of a fraction.</summary>
    internal bool Has(TokenKind kind)
    {
        foreach (var section in numeric)
        {
            if (section.Kind != SectionKind.Number)
                continue;
            foreach (var token in section.Tokens)
            {
                if (token.Kind == kind)
                    return true;
            }
        }
        return false;
    }

    /// <summary>Whether the format is General and nothing else.</summary>
    public bool IsGeneral { get; }

    /// <summary>Whether the format is the text format: what is typed into such a cell stays a text.</summary>
    public bool IsText => numeric.Length == 0 && text is { Tokens: [{ Kind: TokenKind.At }] };

    /// <summary>Whether the code has a third section for numbers: a sheet that hides its zeros still shows a zero through such a format.</summary>
    internal bool HasZeroSection => numeric.Length >= 3;

    string? identity;

    /// <summary>
    /// What Excel tells the number formats of a workbook apart by when it opens it. Two codes that differ only in a
    /// third section for numbers that repeats the first ("0;-0" and "0;-0;0") are one format to it, and so are two
    /// that differ in their writing alone ("0\-0" and "0-0"): the code the workbook names first is the format of all
    /// the cells that name one of them (see <see cref="Styles.Stylesheet.Format"/>).
    /// </summary>
    internal string Identity => identity ??= Identify();

    string Identify()
    {
        if (!IsValid || FormatLexer.Read(Code, Notation.File) is not { Length: > 0 } sections)
            return "?" + Code;
        var texts = sections.Length == 4 || sections[^1].Kind == SectionKind.Text ? 1 : 0;
        if (sections.Length - texts == 3 && Written(sections[2]) == Written(sections[0]))
            sections = texts == 1 ? [sections[0], sections[1], sections[3]] : [sections[0], sections[1]];
        return FormatTranslator.Write(sections, Notation.File, Notation.English);

        static string Written(FormatSection section) => FormatTranslator.Write([section], Notation.File, Notation.English);
    }

    /// <summary>
    /// The format of a code in the notation of files. A code Excel does not take gives a format that shows values as
    /// General does (see <see cref="IsValid"/>).
    /// </summary>
    public static NumberFormat Parse(string code)
    {
        ArgumentNullException.ThrowIfNull(code);
        // A format without a code is General to Excel.
        if (code is "General" or "")
            return General;
        if (Cache.TryGetValue(code, out var format))
            return format;
        format = new NumberFormat(code, Sections(FormatLexer.Read(code, Notation.File)));
        if (Cache.Count < CacheLimit)
            Cache.TryAdd(code, format);
        return format;
    }

    /// <summary>The format of a code in the notation of files; false for a code Excel does not take.</summary>
    public static bool TryParse(string code, [NotNullWhen(true)] out NumberFormat? format)
    {
        format = Parse(code);
        if (format.IsValid)
            return true;
        format = null;
        return false;
    }

    /// <summary>What Excel asks of the sections together; null where it refuses them.</summary>
    static FormatSection[]? Sections(FormatSection[]? sections)
    {
        if (sections == null)
            return null;
        // General in the fourth section stands for the text, as @ does (measured).
        if (sections is [_, _, _, { Kind: SectionKind.General, HasCondition: false } last])
        {
            last.Kind = SectionKind.Text;
            last.Tokens = Array.ConvertAll(last.Tokens, static t => t.Kind == TokenKind.General ? t with { Kind = TokenKind.At } : t);
        }
        // The fourth section is for texts: it has no places for digits and no dates.
        if (sections.Length == 4 && sections[3].Kind != SectionKind.Text && (sections[3].Kind != SectionKind.Number || sections[3].HasDigits))
            return null;
        for (var i = 0; i < sections.Length - 1; i++)
        {
            if (sections[i].Kind == SectionKind.Text)
                return null;
        }
        // Texts are not compared with a number.
        if (sections[^1] is { Kind: SectionKind.Text, HasCondition: true })
            return null;
        // The third section takes what the first two leave: it has no condition of its own.
        var numbers = sections.Length == 4 || sections[^1].Kind == SectionKind.Text ? sections.Length - 1 : sections.Length;
        if (numbers == 3 && sections[2].HasCondition)
            return null;
        return sections;
    }

    /// <summary>
    /// The format behind a built-in format number (the numFmtId of a cell format below 164 that the file gives no code
    /// for) in a culture: 14 is the short date, which a German Excel shows as 31.12.2024. General for numbers no format
    /// stands behind.
    /// </summary>
    public static NumberFormat BuiltIn(int id, Culture culture)
    {
        ArgumentNullException.ThrowIfNull(culture);
        return culture.Words.BuiltIn.TryGetValue(id, out var code) ? Read(code, Notation.English) ?? General : General;
    }

    /// <summary>The built-in format number a code in the notation of files stands for; -1 for a code of its own.</summary>
    internal static int BuiltInId(string code)
    {
        foreach (var (id, known) in Culture.EnUS.Words.BuiltIn)
        {
            // The currency formats are known with their dollar sign between quotes, as files have them, and without.
            if (code == known || id is >= 5 and <= 8 or 42 or 44 && code == known.Replace("$", "\"$\"", StringComparison.Ordinal))
                return id;
        }
        return -1;
    }

    /// <summary>A code as Excel writes it into files: signs that show as they are stand behind a backslash (measured: yyyy-mm-dd is yyyy\-mm\-dd).</summary>
    internal static string Filed(string code) => FormatLexer.Read(code, Notation.File) is { } sections ? FormatTranslator.Write(sections, Notation.File, Notation.File, filed: true) : code;

    /// <summary>The room a file has for a code, in the pieces <see cref="Room"/> counts.</summary>
    const int MostRoom = 255;

    /// <summary>
    /// A code that Excel opens in a file: the code itself, or the same with signs behind a backslash that stand bare in it (yy% as yy\%), or General for one that is
    /// none or too long: Excel refuses the whole file for such ones (measured with 1,100 codes).
    /// </summary>
    internal static string Openable(string code)
    {
        if (!TryParse(code, out _))
            return "General";
        var filed = Filed(code);
        return Room(filed) > MostRoom ? "General" : filed;
    }

    /// <summary>A code that a program gives a cell or a field, as it is.</summary>
    /// <exception cref="FormatException">It is no number format, or longer than Excel takes one.</exception>
    internal static string Taken(string code) => !TryParse(code, out _) ? throw new FormatException($"'{code}' is no number format.")
        : code.Length > 60 && Room(Filed(code)) > MostRoom ? throw new FormatException($"'{code}' is too long for a number format.") : code;

    /// <summary>
    /// What a code takes of the room there is: texts two for each character and one for each piece, the rest a little for each piece, however many places a number has.
    /// So up to 125 characters stand between quotes, 122 beside a number, 83 behind backslashes (measured for 77 codes, right to two or three characters).
    /// </summary>
    static int Room(string code)
    {
        var (room, sections) = (0, 1);
        // Whether the section shows the value, and whether a number has begun in it.
        var (shows, number) = (false, false);
        for (var i = 0; i < code.Length; i++)
        {
            var c = code[i];
            switch (c)
            {
                case '"':
                    var end = code.IndexOf('"', i + 1) is >= 0 and var quote ? quote : code.Length;
                    room += 1 + 2 * (end - i - 1);
                    i = end;
                    break;
                case '\\' or '_' or '*':
                    room += 3;
                    i++;
                    break;
                case '[':
                    var close = code.IndexOf(']', i) is >= 0 and var bracket ? bracket : code.Length;
                    var word = code.AsSpan(i + 1, Math.Max(close - i - 1, 0));
                    if (word is ['$', ..])
                        room += 15 + 2 * (word.IndexOf('-') is >= 0 and var dash ? dash - 1 : word.Length - 1);
                    else
                        room += word is ['<' or '>' or '=', ..] ? 10 : 2;
                    shows |= word is ['$' or 'h' or 'H' or 'm' or 'M' or 's' or 'S', ..];
                    i = close;
                    break;
                case '0' or '#' or '?':
                    var last = i;
                    while (last + 1 < code.Length && code[last + 1] is '0' or '#' or '?' or ',')
                        last++;
                    room += (number ? 3 : 1) + (code.AsSpan(i, last - i + 1).TrimEnd(',').Contains(',') ? 3 : 0);
                    shows = number = true;
                    i = last;
                    break;
                case ';':
                    room += shows ? 5 : 0;
                    shows = number = false;
                    sections++;
                    break;
                case 'E' or 'e' when i + 1 < code.Length && code[i + 1] is '+' or '-':
                    room += 4;
                    i++;
                    break;
                case 'A' or 'a' when i + 4 < code.Length && code[i + 2] == '/':
                    room += 10;
                    i += 4;
                    break;
                case 'G' when code.AsSpan(i).StartsWith("General", StringComparison.Ordinal):
                    shows |= room > 0;
                    room++;
                    i += 6;
                    break;
                case '@':
                    room++;
                    shows = true;
                    break;
                case '.' or '/':
                    room += number ? 2 : 1;
                    break;
                case var letter when char.IsLetter(letter):
                    while (i + 1 < code.Length && code[i + 1] == letter)
                        i++;
                    room++;
                    shows = true;
                    break;
                default:
                    room += 3;
                    break;
            }
        }
        // A text alone takes less than one with more behind it.
        if (sections == 1 && !shows && code is ['"', ..] && code.IndexOf('"', 1) != code.Length - 1)
            room += 3;
        return room + (shows ? 5 : 0) + (sections == 1 ? 4 : sections < 4 ? 3 : 1);
    }

    /// <summary>The code of a built-in format as files have it that write it out: with the currency sign of the culture (_-* #,##0.00\ "€"_-).</summary>
    internal static string? FiledBuiltIn(int id, Culture culture) => culture.Words.BuiltIn.TryGetValue(id, out var code) && FormatLexer.Read(code, Notation.English) is { } sections
        ? FormatTranslator.Write(sections, Notation.English, Notation.File, filed: true).Replace("\"$\"", "\"" + culture.CurrencySymbol + "\"", StringComparison.Ordinal) : null;

    /// <summary>
    /// The format Excel makes of a code it is given: a code that is the one of a built-in format is that format, and
    /// shows the way of the culture ("m/d/yyyy" is the short date, which a German Excel shows as 31.12.2024).
    /// </summary>
    /// <param name="code">The code as an American Excel writes it: a dollar sign stands for the user's currency.</param>
    /// <returns>Null for a code Excel does not take.</returns>
    internal static NumberFormat? Entered(string code, Culture culture) => BuiltInId(code) is var id and > 0 ? BuiltIn(id, culture) : Read(code, Notation.English);

    /// <summary>
    /// What the format makes of a value in a culture: the text with the culture's separators and names, the color of
    /// the section that took the value, and whether it was shown as a date. The text is that of a cell wide enough for
    /// it; <see cref="Worksheet.Text(int, int)"/> gives what a cell of the column's width shows.
    /// </summary>
    /// <param name="date1904">Whether days count from 1904 (see <see cref="FreeSlate.Workbook.Date1904"/>).</param>
    public FormattedValue Format(in CellValue value, Culture culture, bool date1904 = false) => Format(value, culture, date1904, GeneralNumber.MostCells);

    /// <summary>The same with General numbers held to a count of characters, as a narrow column asks for.</summary>
    /// <param name="said">Whether rooms and empty places are blanks as other programs of OpenDocument have them (see <see cref="SaidText"/>).</param>
    /// <param name="decimals">The most decimals such a file has general numbers show; below zero where it says none.</param>
    /// <param name="language">The language of the separators there where the format does not name one; 0 for that of the culture.</param>
    internal FormattedValue Format(in CellValue value, Culture culture, bool date1904, int generalCells, bool said = false, int decimals = -1, int language = 0)
    {
        ArgumentNullException.ThrowIfNull(culture);
        switch (value.Kind)
        {
            case ValueKind.Number:
                return Number(value.Number, culture, date1904, generalCells, said, decimals, language);
            case ValueKind.Text:
                return Text(value.Text, culture, false, said);
            case ValueKind.Logical:
                return Text(said && OwnLanguage != 0 ? SaidLanguage.Logical(OwnLanguage, value.Logical) : culture.Logical(value.Logical), culture, true, said);
            case ValueKind.Error:
                return new FormattedValue(culture.ErrorText(value), bound: true);
            default:
                return new FormattedValue("");
        }
    }

    FormattedValue Text(string value, Culture culture, bool bound, bool said)
    {
        if (text == null)
            return new FormattedValue(value, bound: bound);
        var writer = new FormatWriter(culture, said: said);
        writer.Text(text, value);
        // A text with a fill character has to fit like a number.
        return new FormattedValue(writer.ToString(), text.Color, fillAt: writer.FillAt, fill: writer.Fill, bound: bound || writer.FillAt >= 0, section: text);
    }

    /// <summary>The section a number takes and whether it shows it without its sign; null where none takes it.</summary>
    (FormatSection Section, bool Absolute)? Choose(double value)
    {
        var a = numeric[0];
        if (numeric.Length == 1)
        {
            if (!a.HasCondition)
                return (a, false);
            if (a.Matches(value))
                return (a, a.OnlyNegative);
            // A single section with a condition leaves the other numbers to General; where it is General itself, with
            // nothing beside, Excel gives the others no section at all and the cell shows # signs.
            return a is { Kind: SectionKind.General, Tokens.Length: 1 } ? null : (FormatSection.GeneralSection, a.Operator != ConditionOperator.Equal && a.Operand <= 0);
        }
        var b = numeric[1];
        if (numeric.Length == 2)
        {
            if (a.HasCondition && !b.HasCondition)
                return a.Matches(value) ? (a, a.OnlyNegative) : (b, a.Operator != ConditionOperator.Equal && a.Operand <= 0);
            if (!a.HasCondition && !b.HasCondition)
                return value >= 0 ? (a, false) : (b, true);
            if (a.HasCondition ? a.Matches(value) : value > 0)
                return (a, a.HasCondition && a.OnlyNegative);
            return b.Matches(value) ? (b, b.OnlyNegative) : null;
        }
        if (a.HasCondition ? a.Matches(value) : value > 0)
            return (a, a.HasCondition && a.OnlyNegative);
        if (b.HasCondition ? b.Matches(value) : value < 0)
            return (b, !b.HasCondition || b.OnlyNegative);
        return (numeric[2], false);
    }

    static readonly FormattedValue Hashes = new("#", overflow: true, bound: true);

    FormattedValue Number(double value, Culture culture, bool date1904, int generalCells, bool said, int decimals = -1, int language = 0)
    {
        if (!double.IsFinite(value))
            return Hashes;
        // A number too small to be a normal one shows as zero (measured: TEXT(EXP(-740),"0,00E+00") is "0,00E+00").
        if (value == 0 || double.IsSubnormal(value))
            value = 0;
        // A format for texts only shows numbers as General does.
        if (numeric.Length == 0)
        {
            var plain = GeneralNumber.Text(Digits15.Of(value), generalCells, culture.DecimalSeparator);
            return plain == null ? Hashes : new FormattedValue(value < 0 ? "-" + plain : plain, general: true, bound: true);
        }
        if (Choose(value) is not var (section, absolute))
            return Hashes;
        var minus = value < 0 && !absolute && !(said && section is { Kind: SectionKind.Date, HasElapsed: false });
        var numerals = (numeric[0].Digits | numeric[0].Spelling) == 0 ? null : Numerals.Of(numeric[0], culture);
        var writer = new FormatWriter(culture, numerals, said, section.OwnLanguage != 0 ? section.OwnLanguage : language, decimals);
        if (!writer.Number(section, value, date1904, generalCells))
            return Hashes;
        // A negative number that shows as nothing but zeros is shown as the same number above zero would be.
        if (minus && section.HasDigits && !writer.NonZero)
        {
            if (Choose(-value) is not var (again, _))
                return Hashes;
            section = again;
            minus = false;
            writer = new FormatWriter(culture, numerals, said, section.OwnLanguage != 0 ? section.OwnLanguage : language, decimals);
            if (!writer.Number(section, -value, date1904, generalCells))
                return Hashes;
        }
        var shown = writer.ToString();
        var fillAt = writer.FillAt;
        if (minus)
        {
            shown = "-" + shown;
            if (fillAt >= 0)
                fillAt++;
        }
        return new FormattedValue(shown, section.Color, section.Kind == SectionKind.Date, fillAt: fillAt, fill: writer.Fill, general: section.Kind == SectionKind.General, bound: true, section: section);
    }

    /// <summary>
    /// Shows a value by a format code in a culture's own notation ("0,00", "TT.MM.JJJJ" in German): what the TEXT
    /// function does. False where the culture's Excel does not take the code or the format cannot show the value
    /// (TEXT answers #VALUE! then). An empty value counts as zero; fill characters are left out.
    /// </summary>
    public static bool TryFormatLocal(in CellValue value, string localCode, Culture culture, bool date1904, out string text)
    {
        ArgumentNullException.ThrowIfNull(localCode);
        ArgumentNullException.ThrowIfNull(culture);
        text = "";
        if (Local(localCode, culture) is not { } format)
            return false;
        var result = format.Format(value.IsEmpty ? CellValue.From(0.0) : value, culture, date1904);
        // What a format makes of a text has 255 characters at most, as in a cell (measured: TEXT(REPT("a",300),"@@")
        // is #VALUE!); a text the format adds nothing to stays as it is.
        if (result.Overflow || value.Kind == ValueKind.Text && result.Text.Length > 255 && (result.Text.Length != value.Text.Length || result.FillAt >= 0))
            return false;
        text = result.Text;
        return true;
    }

    /// <summary>A code read in one notation and written in another, built-in formats left aside; null for a code Excel does not take.</summary>
    internal static string? Translate(string code, Notation from, Notation to) =>
        Sections(FormatLexer.Read(code, from)) is { } sections ? FormatTranslator.Write(sections, from, to) : null;

    /// <summary>The format of a code in a culture's notation; null for a code its Excel does not take.</summary>
    internal static NumberFormat? Local(string localCode, Culture culture) => Read(localCode, culture.Words.Notation);

    /// <summary>The format of a code in a notation users write; null for a code Excel does not take.</summary>
    static NumberFormat? Read(string code, Notation notation)
    {
        if (LocalCache.TryGetValue((notation, code), out var format))
            return format;
        var sections = Sections(FormatLexer.Read(code, notation));
        format = sections == null ? null : new NumberFormat(FormatTranslator.Write(sections, notation, Notation.File), sections);
        if (LocalCache.Count < CacheLimit)
            LocalCache.TryAdd((notation, code), format);
        return format;
    }

    /// <summary>
    /// A code of the notation of files in a culture's notation, as its users see and type it: "#,##0.00" is "#.##0,00"
    /// in German, "dd/mm/yyyy" is "TT.MM.JJJJ", "General" is "Standard", "[Red]" is "[Rot]", and the user's currency
    /// sign stands without its quotes. A code Excel does not take comes back as it is. The code is taken as a file
    /// has it for a format of its own; what a built-in format number looks like in the culture
    /// <see cref="BuiltInLocal"/> tells.
    /// </summary>
    public static string ToLocal(string code, Culture culture)
    {
        ArgumentNullException.ThrowIfNull(code);
        ArgumentNullException.ThrowIfNull(culture);
        return FormatLexer.Read(code, Notation.File) is { } sections ? FormatTranslator.Write(sections, Notation.File, culture.Words.Notation) : code;
    }

    /// <summary>
    /// The code of a built-in format number in a culture's notation, as the culture's Excel shows it in its list of
    /// formats: 14 is "TT.MM.JJJJ" in German. "Standard", the culture's word for General, for a number no format stands behind.
    /// </summary>
    public static string BuiltInLocal(int id, Culture culture)
    {
        ArgumentNullException.ThrowIfNull(culture);
        var notation = culture.Words.Notation;
        return culture.Words.BuiltIn.TryGetValue(id, out var code) && FormatLexer.Read(code, Notation.English) is { } sections
            ? FormatTranslator.Write(sections, Notation.English, notation)
            : notation.General;
    }

    /// <summary>
    /// A code of a culture's notation in the notation of files; null for a code the culture's Excel does not take. The
    /// culture's form of a built-in format gives that format's American code ("TT.MM.JJJJ" gives "m/d/yyyy"), as
    /// Excel reads it: <see cref="Worksheet.SetNumberFormat(int, int, string)"/> makes the built-in format of it.
    /// </summary>
    public static string? FromLocal(string localCode, Culture culture)
    {
        ArgumentNullException.ThrowIfNull(localCode);
        ArgumentNullException.ThrowIfNull(culture);
        var notation = culture.Words.Notation;
        if (Sections(FormatLexer.Read(localCode, notation)) is not { } sections)
            return null;
        // The culture's form of a built-in format is that format, which files know by its American code, unless the
        // culture's Excel writes it as a code of its own.
        if (culture.Words.BuiltInCode(FormatTranslator.Write(sections, notation, notation)) is { } american
            && !culture.Words.SpelledOut.Contains(BuiltInId(american)))
            return american;
        return FormatTranslator.Write(FormatTranslator.Regrouped(sections), notation, Notation.File);
    }

    /// <summary>
    /// A code as an American Excel writes it (macros read and write formats that way) in a culture's notation; the
    /// code of a built-in format reads as the culture has that format.
    /// </summary>
    internal static string FromAmerican(string code, Culture culture)
    {
        if (BuiltInId(code) is var id and > 0 && culture.Words.BuiltIn.TryGetValue(id, out var own))
            code = own;
        return FormatLexer.Read(code, Notation.English) is { } sections ? FormatTranslator.Write(sections, Notation.English, culture.Words.Notation) : code;
    }

    /// <summary>The notation macros give and read the formats of charts in: English words between the separators of the user's language (measured: vbaexcel3/10, TickFormats).</summary>
    static Notation Mixed(Culture culture) => culture.Words.Notation is var own && own.IsEnglish ? own : new Notation(own.Decimal, own.Group, own.DateSeparator, Language.English, "", own.TimeSeparator);

    /// <summary>A code in that notation in the one of files; null for a code Excel does not take.</summary>
    internal static string? FromMixed(string code, Culture culture) =>
        Mixed(culture) is var mixed && Sections(FormatLexer.Read(code, mixed)) is { } sections ? FormatTranslator.Write(FormatTranslator.Regrouped(sections), mixed, Notation.File) : null;

    /// <summary>A code of files in that notation.</summary>
    internal static string ToMixed(string code, Culture culture) => FormatLexer.Read(code, Notation.File) is { } sections ? FormatTranslator.Write(sections, Notation.File, Mixed(culture)) : code;

    /// <summary>
    /// A code macros give, as an American Excel writes it, in the notation of files: its dollar sign is the user's currency sign. The code of a built-in format is that
    /// format; the culture's way to write one is a format of its own (measured: dd.mm.yyyy stays that in a German Excel). Null for a code Excel does not take.
    /// </summary>
    internal static string? FiledAmerican(string code, Culture culture) => BuiltInId(code) >= 0 ? code
        : Sections(FormatLexer.Read(code, Notation.English)) is { } sections
            ? FormatTranslator.Write(FormatTranslator.Regrouped(sections), Notation.English, Notation.File, currency: culture.Words.Notation.Currency) : null;

    /// <summary>
    /// A code of the notation of files as macros see it, which is how an American Excel writes it: the sign of the user's currency is a dollar sign. The built-in formats
    /// files hold in the words of the user's Excel, those of money and accounting, are told as the American ones too (measured: 43 is _(* #,##0.00_)… in a German Excel).
    /// </summary>
    internal static string AmericanOf(string code, Culture culture)
    {
        if (BuiltInId(code) is var id and >= 0)
            return FormatWords.English.BuiltIn[id];
        if (FormatLexer.Read(code, Notation.File) is not { } sections)
            return code;
        var told = FormatTranslator.Write(sections, Notation.File, Notation.English, currency: culture.Words.Notation.Currency);
        foreach (var spelled in culture.Words.SpelledOut)
        {
            if (culture.Words.BuiltIn[spelled] == told)
                return FormatWords.English.BuiltIn[spelled];
        }
        return told;
    }

    /// <summary>A code of a culture's notation as an American Excel writes it; null for a code the culture's Excel does not take.</summary>
    internal static string? ToAmerican(string localCode, Culture culture)
    {
        var notation = culture.Words.Notation;
        if (Sections(FormatLexer.Read(localCode, notation)) is not { } sections)
            return null;
        return culture.Words.BuiltInCode(FormatTranslator.Write(sections, notation, notation)) ?? FormatTranslator.Write(sections, notation, Notation.English);
    }

    public override string ToString() => Code;
}
