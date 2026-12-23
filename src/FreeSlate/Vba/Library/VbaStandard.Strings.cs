using System.Text;
using FreeSlate.Xlsx;

namespace FreeSlate.Vba.Library;

/// <summary>The functions for texts. They count characters from 1; those whose names end with B count bytes, two for a character.</summary>
static partial class VbaStandard
{
    /// <summary>The code page of the texts macros read and write as bytes: that of Western languages.</summary>
    internal static readonly Encoding Ansi = CodePagesEncodingProvider.Instance.GetEncoding(1252, new EncoderReplacementFallback("?"), new DecoderReplacementFallback("?"))!;

    static void DescribeStrings(VbaModuleBuilder m)
    {
        m.Function("Asc(String As String) As Integer", a => VbaValue.Integer(AnsiCode(First(a))), "The number of a text's first character in the code page of the system.");
        m.Function("AscB(String As String) As Byte", a => OddText.Bytes(a[0].o) is { Length: > 0 } bytes ? VbaValue.Byte(bytes[0]) : throw VbaErrors.Invalid(), "The first byte of a text.");
        m.Function("AscW(String As String) As Integer", a => VbaValue.Integer(unchecked((short)First(a))), "The Unicode number of a text's first character, negative from 32768 on.");
        Same(m, "Chr", "CharCode As Long", a => AnsiCharacter(Long(a, 0)), "The character with a number in the code page of the system.");
        Same(m, "ChrB", "CharCode As Byte", a => VbaValue.RawText(OddText.From([(byte)a[0].bits])), "A text of one byte.");
        Same(m, "ChrW", "CharCode As Long", a => Long(a, 0) is var code and >= -32768 and <= 65535 ? ((char)code).ToString() : throw VbaErrors.Invalid(), "The character with a Unicode number.");
        Pair(m, "LCase", "", a => a.Region.Lower(Text(a, 0)), "A text in small letters.");
        Pair(m, "UCase", "", a => a.Region.Upper(Text(a, 0)), "A text in capital letters.");
        Pair(m, "Left", ", Length As Long", a => Raw(a) is var text && Count(a, 1) is var count && count < OddText.Length(text) ? OddText.Part(text, 0, count) : OddText.Of(text), "So many characters from the beginning of a text.");
        Pair(m, "Right", ", Length As Long", a => Raw(a) is var text && Count(a, 1) is var count && OddText.Length(text) is var length && count < length ? OddText.Part(text, length - count, count) : OddText.Of(text),
            "So many characters from the end of a text.");
        Pair(m, "Mid", ", Start As Long, [Length]", Middle, "Characters from the middle of a text.");
        Pair(m, "LeftB", ", Length As Long", a => OfBytes(a, bytes => bytes[..Math.Min(bytes.Length, Count(a, 1))]), "So many bytes from the beginning of a text.");
        Pair(m, "RightB", ", Length As Long", a => OfBytes(a, bytes => bytes[^Math.Min(bytes.Length, Count(a, 1))..]), "So many bytes from the end of a text.");
        Pair(m, "MidB", ", Start As Long, [Length]", a => OfBytes(a, bytes => Part(bytes.Length, a) is var (from, count) ? bytes[from..(from + count)] : []), "Bytes from the middle of a text.");
        Pair(m, "LTrim", "", a => Text(a, 0).TrimStart(' '), "A text without the blanks at its beginning.");
        Pair(m, "RTrim", "", a => Text(a, 0).TrimEnd(' '), "A text without the blanks at its end.");
        Pair(m, "Trim", "", a => Text(a, 0).Trim(' '), "A text without the blanks at its beginning and end.");
        Same(m, "Space", "Number As Long", a => Repeat(' ', Long(a, 0)), "So many blanks.");
        Same(m, "String", "Number As Long, Character", Repeated, "A character so many times.");
        m.Function("InStr([Start], [String1], [String2], [Compare As VbCompareMethod])", a => Find(a, false), "Where a text stands in another, 0 for nowhere.");
        m.Function("InStrB([Start], [String1], [String2], [Compare As VbCompareMethod])", a => Find(a, true), "Where a text stands in another, counted in bytes.");
        m.Function("InStrRev(StringCheck As String, StringMatch As String, [Start As Long = -1], [Compare As VbCompareMethod]) As Long", FindLast, "Where a text stands in another for the last time, 0 for nowhere.");
        m.Function("Replace(Expression As String, Find As String, Replace As String, [Start As Long = 1], [Count As Long = -1], [Compare As VbCompareMethod]) As String", Replace,
            "A text with another in the place of a third.");
        m.Function("Split(Expression As String, [Delimiter], [Limit As Long = -1], [Compare As VbCompareMethod])", Split, "The pieces of a text between delimiters, as an array.");
        m.Function("Join(SourceArray, [Delimiter]) As String", Join, "The texts of an array in one, with a delimiter between.");
        m.Function("Filter(SourceArray, Match As String, [Include As Boolean = True], [Compare As VbCompareMethod])", Filter, "The texts of an array that have another in them, or have not.");
        m.Function("StrReverse(Expression As String) As String", a =>
        {
            var characters = Text(a, 0).ToCharArray();
            System.Array.Reverse(characters);
            return new string(characters);
        }, "A text from its end to its beginning.");
        m.Function("StrComp(String1, String2, [Compare As VbCompareMethod])", a => a[0].IsNull || a[1].IsNull ? VbaValue.Null : VbaValue.Integer((short)Math.Sign(VbaOperators.Order(a.Region.ToRawText(a[0]), a.Region.ToRawText(a[1]), a.Region, ByText(a, 2, refusesTwo: true)))),
            "The order of two texts: -1, 0 or 1.");
        m.Function("StrConv(String, Conversion As VbStrConv, [LocaleID As Long = 0])", Converted, "A text in other letters, or its bytes in the code page of the system.");
        m.Function("Len(Expression)", a => a[0].kind == VbaKind.Null ? VbaValue.Null : Length(a), "How many characters a text has; of a variable of another type, how many bytes.");
        m.Function("LenB(Expression As Any)", a => a[0].kind == VbaKind.Null ? VbaValue.Null : a[0].kind == VbaKind.String ? OddText.ByteCount(a[0].o) : 2 * Length(a), "How many bytes a text has.");
        Same(m, "Format", "Expression, [Format], [FirstDayOfWeek As VbDayOfWeek = vbSunday], [FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1]", a =>
            Formatting.Format(a[0], a.Has(1) ? Text(a, 1) : "", Long(a, 2), Long(a, 3), a.Region), "A value as a text in a format.");
        m.Function("FormatDateTime(Expression, [NamedFormat As VbDateTimeFormat = vbGeneralDate]) As String", a => a[0].IsNull ? "" : Formatting.DateTime(a.Region.ToDate(a[0]), Long(a, 1), a.Region), "A date or a time as the region writes it.");
        foreach (var (name, kind) in new[] { ("FormatNumber", 'N'), ("FormatPercent", 'P'), ("FormatCurrency", 'C') })
        {
            m.Function(name + "(Expression, [NumDigitsAfterDecimal As Long = -1], [IncludeLeadingDigit As VbTriState = vbUseDefault], [UseParensForNegativeNumbers As VbTriState = vbUseDefault], [GroupDigits As VbTriState = vbUseDefault]) As String",
                a => Formatting.Number(a[0], kind, Long(a, 1), Long(a, 2), Long(a, 3), Long(a, 4), a.Region), "A number as the region writes it.");
        }
        m.Function("MonthName(Month As Long, [Abbreviate As Boolean = False]) As String", a =>
            Long(a, 0) is var month and >= 1 and <= 12 ? (a[1] ? a.Region.Words.Names.ShortMonths : a.Region.Words.Names.Months)[month - 1] : throw VbaErrors.Invalid(), "The name of a month.");
        m.Function("WeekdayName(Weekday As Long, [Abbreviate As Boolean = False], [FirstDayOfWeek As VbDayOfWeek = vbUseSystemDayOfWeek]) As String", a =>
        {
            var (day, first) = (Long(a, 0), FirstDay(a, 2));
            if (day is < 1 or > 7)
                throw VbaErrors.Invalid();
            return (a[1] ? a.Region.Words.Names.ShortDays : a.Region.Words.Names.Days)[(first + day - 2) % 7];
        }, "The name of a day of the week.");
    }

    // ---- Characters

    static char First(in VbaArguments a) => Text(a, 0) is { Length: > 0 } text ? text[0] : throw VbaErrors.Invalid();

    static short AnsiCode(char c) => CodePage.Code(c);

    static VbaValue AnsiCharacter(int code) => code is >= 0 and <= 255 ? AnsiText([(byte)code]) : throw VbaErrors.Invalid();

    /// <summary>Bytes in the code page of the system as a text: the five codes it does not use stay what they are.</summary>
    internal static string AnsiText(ReadOnlySpan<byte> bytes)
    {
        var text = string.Create(bytes.Length, bytes, static (span, bytes) =>
        {
            for (var i = 0; i < span.Length; i++)
                span[i] = CodePage.Character(bytes[i]);
        });
        return text;
    }

    /// <summary>A text as bytes in the code page of the system: what it does not have is what resembles it, else "?".</summary>
    internal static byte[] AnsiBytes(string text)
    {
        var bytes = new byte[text.Length];
        for (var i = 0; i < bytes.Length; i++)
            bytes[i] = CodePage.Code(text[i]);
        return bytes;
    }

    // ---- Pieces

    /// <summary>A number of characters, which is not negative.</summary>
    static int Count(in VbaArguments a, int index) => Long(a, index) is var count and >= 0 ? count : throw VbaErrors.Invalid();

    static (int From, int Count) Part(int length, in VbaArguments a)
    {
        var (start, count) = (Long(a, 1), a.Has(2) ? Long(a, 2) : int.MaxValue);
        if (start < 1 || count < 0)
            throw VbaErrors.Invalid();
        return start > length ? (length, 0) : (start - 1, Math.Min(count, length - start + 1));
    }

    static VbaValue Middle(VbaArguments a)
    {
        var text = Raw(a);
        var (from, count) = Part(OddText.Length(text), a);
        return OddText.Part(text, from, count);
    }

    /// <summary>The first argument as a text, of a long one not its characters yet.</summary>
    static object? Raw(in VbaArguments a) => a[0] is var value && value.kind == VbaKind.String ? value.o : a.Region.ToText(value);

    static VbaValue OfBytes(in VbaArguments a, Func<byte[], byte[]> part) => VbaValue.RawText(OddText.From(part(OddText.Bytes(a.Region.ToRawText(a[0])))));

    static string Repeat(char c, int count) => count is >= 0 and <= 500_000_000 ? new string(c, count) : throw (count < 0 ? VbaErrors.Invalid() : VbaErrors.Raise(VbaErrors.StringSpace));

    /// <summary>String(3, "ab") is "aaa", String(3, 65) "AAA": of a larger number the last byte counts.</summary>
    static VbaValue Repeated(VbaArguments a)
    {
        var (count, value) = (Long(a, 0), a[1]);
        if (count < 0)
            throw VbaErrors.Invalid();
        if (value.IsNull)
            return VbaValue.Null;
        if (value.kind == VbaKind.String)
            return value.Characters is { Length: > 0 } text ? Repeat(text[0], count) : throw VbaErrors.Invalid();
        var code = a.Region.ToInteger(value);
        return Repeat(AnsiText([(byte)code])[0], count);
    }

    static VbaValue Length(in VbaArguments a) => a[0].kind switch
    {
        VbaKind.String => OddText.Length(a[0].o),
        VbaKind.Record => a[0].RecordValue.Type.Size,
        VbaKind.Object => throw VbaErrors.Raise(a[0].o == null ? VbaErrors.ObjectNotSet : VbaErrors.NoSuchMember),
        _ => a.Region.ToText(a[0]).Length,
    };

    // ---- Finding

    /// <summary>
    /// Whether texts are compared as the user's language orders them (vbTextCompare). Where nothing is said it is as the module of the program says (Option Compare); any
    /// number above 0 is the language of a system, 2 (vbDatabaseCompare) is refused by some functions and by others not.
    /// </summary>
    static bool ByText(in VbaArguments a, int index, bool refusesTwo = false)
    {
        if (!a.Has(index))
            return a.Caller?.Running?.ComparesText ?? false;
        return Long(a, index) switch { 0 => false, 2 when refusesTwo => throw VbaErrors.Invalid(), >= 1 and <= 65535 => true, _ => throw VbaErrors.Invalid() };
    }

    /// <summary>Where a text stands in another from a place on and how long it is there ("ß" is "ss" where texts are compared by language); -1 for nowhere.</summary>
    static (int At, int Length) IndexOf(string text, string wanted, int from, bool byText, VbaRegion region) =>
        byText ? region.IndexOf(text, wanted, from) : (text.IndexOf(wanted, from, StringComparison.Ordinal), wanted.Length);

    static VbaValue Find(VbaArguments a, bool bytes)
    {
        // "InStr(text, wanted)": with two arguments the first is the text and not the start.
        var (start, text, wanted) = a.Has(2) ? (a[0], a[1], a[2]) : (VbaValue.Missing, a[0], a[1]);
        if (wanted.IsMissing || text.IsMissing)
            throw VbaErrors.Raise(VbaErrors.ArgumentNotOptional);
        var byText = ByText(a, 3, refusesTwo: true);
        if (start.IsNull)
            throw VbaErrors.Raise(VbaErrors.InvalidNull);
        var from = start.IsMissing ? 1 : a.Region.ToLong(start);
        if (from < 1)
            throw VbaErrors.Invalid();
        if (text.IsNull || wanted.IsNull)
            return VbaValue.Null;
        if (bytes)
        {
            var (all, piece) = (OddText.Bytes(a.Region.ToRawText(text)), OddText.Bytes(a.Region.ToRawText(wanted)));
            if (piece.Length == 0 && all.Length > 0)
                return from;
            if (from > all.Length)
                return 0;
            return all.AsSpan(from - 1).IndexOf(piece) is var found and >= 0 ? found + from : 0;
        }
        var (within, what) = (a.Region.ToText(text), a.Region.ToText(wanted));
        // Nothing is found right where the search begins, and be that behind the end; in an empty text nothing is.
        if (what.Length == 0 && within.Length > 0)
            return from;
        if (from > within.Length)
            return 0;
        return IndexOf(within, what, from - 1, byText, a.Region).At + 1;
    }

    static VbaValue FindLast(VbaArguments a)
    {
        var (text, wanted, start, byText) = (Text(a, 0), Text(a, 1), Long(a, 2), ByText(a, 3));
        if (start is 0 or < -1)
            throw VbaErrors.Invalid();
        if (text.Length == 0 || start > text.Length)
            return 0;
        var end = start < 0 ? text.Length : start;
        if (wanted.Length == 0)
            return end;
        if (byText)
            return a.Region.LastIndexOf(text[..end], wanted) + 1;
        return text.AsSpan(0, end).LastIndexOf(wanted) + 1;
    }

    static VbaValue Replace(VbaArguments a)
    {
        var (text, wanted, put) = (Text(a, 0), Text(a, 1), Text(a, 2));
        var (start, most, byText) = (Long(a, 3), Long(a, 4), ByText(a, 5));
        if (start < 1 || most < -1)
            throw VbaErrors.Invalid();
        if (start > text.Length)
            return "";
        text = text[(start - 1)..];
        if (wanted.Length == 0 || most == 0)
            return text;
        if (!byText && most < 0)
            return text.Replace(wanted, put, StringComparison.Ordinal);
        var made = new StringBuilder();
        var from = 0;
        while (most != 0 && IndexOf(text, wanted, from, byText, a.Region) is (>= 0 and var found, var length))
        {
            made.Append(text, from, found - from).Append(put);
            from = found + length;
            if (most > 0)
                most--;
        }
        return made.Append(text, from, text.Length - from).ToString();
    }

    static VbaValue Split(VbaArguments a)
    {
        var (text, by, limit, byText) = (Text(a, 0), a.Has(1) ? Text(a, 1) : " ", Long(a, 2), ByText(a, 3));
        if (limit < -1)
            throw VbaErrors.Invalid();
        // Split("") has no piece, Split("", "") one that is empty.
        if (limit == 0 || text.Length == 0 && by.Length > 0)
            return VbaArray.Of(System.Array.Empty<string>());
        if (by.Length == 0)
            return VbaArray.Of([text]);
        if (!byText && limit < 0)
            return VbaArray.Of(text.Split(by));
        var pieces = new List<string>();
        var from = 0;
        while ((limit < 0 || pieces.Count < limit - 1) && IndexOf(text, by, from, byText, a.Region) is (>= 0 and var found, var length))
        {
            pieces.Add(text[from..found]);
            from = found + length;
        }
        pieces.Add(text[from..]);
        return VbaArray.Of(pieces);
    }

    /// <summary>The texts of an array with one dimension, which Join and Filter need.</summary>
    static string[] Texts(in VbaArguments a)
    {
        var array = a[0].AsArray ?? throw VbaErrors.Mismatch();
        if (array.Rank == 0)
            throw VbaErrors.Raise(VbaErrors.Subscript);
        if (array.Rank != 1 || array.Kind is not (VbaKind.String or VbaKind.Variant))
            throw array.Rank != 1 ? VbaErrors.Invalid() : VbaErrors.Mismatch();
        var texts = new string[array.Length];
        for (var i = 0; i < texts.Length; i++)
            texts[i] = a.Region.ToText(array.Get(i));
        return texts;
    }

    static VbaValue Join(VbaArguments a) => string.Join(a.Has(1) ? Text(a, 1) : " ", Texts(a));

    static VbaValue Filter(VbaArguments a)
    {
        var (match, include, byText, region) = (Text(a, 1), (bool)a[2], ByText(a, 3, refusesTwo: true), a.Region);
        return VbaArray.Of(Texts(a).Where(text => IndexOf(text, match, 0, byText, region).At >= 0 == include).ToList());
    }

    // ---- StrConv

    static VbaValue Converted(VbaArguments a)
    {
        if (a[0].IsNull)
            return VbaValue.Null;
        var (conversion, region) = (Long(a, 1), a.Region);
        // An array of bytes is the text whose bytes they are.
        var raw = a[0].AsArray?.AsBytes is { } given ? OddText.From(given) : region.ToRawText(a[0]);
        var made = OddText.Of(raw);
        // The letters go through the code page of the system: "Ω" comes out as "O", what the page has nothing for as "?".
        switch (conversion & 3)
        {
            case 1:
                made = AnsiText(AnsiBytes(region.Upper(AnsiText(AnsiBytes(made)))));
                break;
            case 2:
                made = AnsiText(AnsiBytes(region.Lower(AnsiText(AnsiBytes(made)))));
                break;
            case 3:
                made = Proper(AnsiText(AnsiBytes(made)), region);
                break;
        }
        switch (conversion & ~3)
        {
            case 0:
                return conversion == 0 ? throw VbaErrors.Invalid() : made;
            case 64:
                return AnsiText((conversion & 3) == 0 ? OddText.Bytes(raw) : OddText.Bytes(made));
            case 128:
                return VbaValue.RawText(OddText.From(AnsiBytes(made)));
            default:
                // Wide and narrow letters, Katakana and Hiragana: only where the language of the system has them.
                throw VbaErrors.Invalid();
        }
    }

    /// <summary>Every word with a capital letter: a word begins behind a blank, the end of a line, a tab or a character 0, not behind another sign ("Hello-world").</summary>
    static string Proper(string text, VbaRegion region)
    {
        var made = region.Lower(text).ToCharArray();
        var inWord = false;
        for (var i = 0; i < made.Length; i++)
        {
            var c = made[i];
            if (!inWord)
                made[i] = region.Upper(c.ToString())[0];
            inWord = c is not (' ' or '\0' or >= '\t' and <= '\r');
        }
        return new string(made);
    }
}
