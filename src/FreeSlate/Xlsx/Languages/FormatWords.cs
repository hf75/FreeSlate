using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx;

/// <summary>
/// The formats a region has behind the built-in format numbers, by rule from what Windows says of it. The rules give
/// the formats measured of Germany and those of the United States (XlsxCheck languages); that they hold for others is
/// read from workbooks the Excel of other regions wrote (the Netherlands, China, Britain, Brazil, Hungary), where the
/// currency's formats stand in full; which signs and digits the dates 15 to 17 have elsewhere is not measured.
/// </summary>
sealed partial class FormatWords
{
    /// <param name="language">The language Excel speaks, which its new sheets go by; the notation of formats goes by the region's own language.</param>
    public static FormatWords Of(Region region, Language language)
    {
        var words = new FormatWords
        {
            Names = region.Names,
            DateSeparator = region.DateSeparator,
            TimeSeparator = region.TimeSeparator,
            ColumnDigits = language.ColumnDigits,
            PageMargin = language.PageMargin,
            LongDate = region.Code(region.LongDate, separators: false),
            LongTime = region.Code(region.LongTime, separators: false),
            ShortTime = region.Code(region.ShortTime, separators: false),
            CurrencyAfter = region.Positive is 1 or 3,
            Notation = new Notation(region.Decimal, region.Group, region.DateSeparator, Language.Of(region.Name), region.Currency, region.TimeSeparator),
            SpelledOut = region.Name.EndsWith("-US", StringComparison.Ordinal) ? [] : [5, 6, 7, 8, 41, 42, 43, 44],
        };
        Dates(words.BuiltIn, region);
        Money(words.BuiltIn, region);
        // Typed amounts bring the currency's formats with red negative numbers, as files have them (measured in German).
        words.EntryCurrency = Filed(words.BuiltIn[6]);
        words.EntryCurrencyDecimals = Filed(words.BuiltIn[8]);
        return words;

        string Filed(string code) => FormatTranslator.Write(FormatLexer.Read(code, Notation.English)!, Notation.English, Notation.File, filed: true)
            .Replace("\"$\"", "\"" + region.Currency + "\"", StringComparison.Ordinal);
    }

    static void Dates(Dictionary<int, string> formats, Region region)
    {
        var day = region.TwoDigitDay ? "dd" : "d";
        var hour = region.TwoDigitHour ? "hh:mm" : "h:mm";
        // A month's name stands between hyphens where the numbers of a date stand between slashes ("31-Dec-24"), but in Brazil;
        // else between what they do ("31.дек.24").
        var between = region.DateSeparator == "/" && region.Name != "pt-BR" ? "-" : "/";
        formats[14] = region.Code(region.ShortDate, separators: true);
        if (region.Name.StartsWith("de-", StringComparison.Ordinal) && region.DateSeparator == ".")
            (formats[15], formats[16], formats[17]) = (day + "/ mmm yy", day + "/ mmm", "mmm yy");
        else
            (formats[15], formats[16], formats[17]) = (day + between + "mmm" + between + "yy", day + between + "mmm", "mmm" + between + "yy");
        formats[20] = hour;
        formats[21] = hour + ":ss";
        formats[22] = formats[14] + " " + hour;
    }

    /// <summary>
    /// The formats of amounts (5 to 8), of numbers (37 to 40) and of the accountants' columns (41 to 44), after the way
    /// the region writes a negative amount. In a column the room of the minus or the parenthesis stands on both sides of
    /// a positive number: the width of a minus where the minus stands outermost, that of a blank where it stands before
    /// the digits. Where the currency follows a parenthesis, as in French Canada, the parenthesis closes before it.
    /// </summary>
    static void Money(Dictionary<int, string> formats, Region region)
    {
        var negative = region.Negative;
        // Japanese workbooks have the minus behind the yen sign, whatever Windows says.
        if (region.Name == "ja-JP")
            negative = 2;
        var parentheses = negative is 0 or 4 or 14 or 15;
        var inside = negative is 2 or 12;
        var trailing = negative is 3 or 7 or 10 or 11;
        var after = region.Positive is 1 or 3;
        var blank = region.Positive is 2 or 3 ? " " : "";
        // The Indian rupee stands right before a positive amount and apart from a negative one.
        var apart = negative >= 8 ? " " : "";
        for (var decimals = 0; decimals < 2; decimals++)
        {
            var digits = decimals == 0 ? "#,##0" : "#,##0.00";
            // The room a sign behind the number takes: right of a positive number stands as much.
            var room = parentheses ? "_)" : trailing ? "_-" : "";
            var positive = after ? digits + blank + "$" + room : "$" + blank + digits + room;
            var amount = after ? digits + apart + "$" : "$" + apart + digits;
            var less = parentheses ? "(" + amount + ")" : trailing ? amount + "-" : inside ? "$" + apart + "-" + digits : "-" + amount;
            formats[5 + 2 * decimals] = positive + ";" + less;
            formats[6 + 2 * decimals] = positive + ";[Red]" + less;
            formats[37 + 2 * decimals] = parentheses ? digits + "_);(" + digits + ")" : digits + ";-" + digits;
            formats[38 + 2 * decimals] = parentheses ? digits + "_);[Red](" + digits + ")" : digits + ";[Red]-" + digits;
            formats[41 + 2 * decimals] = Columns(digits, "", "", decimals > 0);
            formats[42 + 2 * decimals] = after ? Columns(digits, "", blank + "$", decimals > 0) : Columns(digits, "$" + blank, "", decimals > 0);
        }

        string Columns(string digits, string before, string behind, bool decimals)
        {
            var (left, right) = parentheses && !after ? ("_(", "_)") : inside || parentheses ? ("_ ", "_ ") : ("_-", "_-");
            var nothing = "\"-\"" + (decimals ? "??" : "");
            if (parentheses && after)
                return $"_ * {digits}_){behind}_ ;_ * ({digits}){behind}_ ;_ * {nothing}_){behind}_ ;_ @_ ";
            var less = parentheses ? left + before + "* (" + digits + ")" + behind
                : inside ? left + before + "* -" + digits + behind + right
                : trailing ? left + before + "* " + digits + "-" + behind
                : "-" + before + "* " + digits + behind + right;
            return $"{left}{before}* {digits}{behind}{right};{less};{left}{before}* {nothing}{behind}{right};{left}@{right}";
        }
    }
}
