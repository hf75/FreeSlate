using System.Globalization;

namespace FreeSlate.Xlsx;

// Dates and times typed with the signs of East Asia: "2026年1月2日", "1月2日", "10時30分", "2026년 1월 2일", "令和8年1月2日", "R8.1.2",
// "民國115年1月2日". In the regions that write them they read as what the region's built-in formats show (ECMA-376, 18.8.30),
// and bring these formats; that is not measured. In German Excel all of them are texts, whatever format the cell has (measured).
public sealed partial class Culture
{
    /// <summary>The signs a language writes behind the parts of a date and of a time.</summary>
    sealed record DateSigns(string Year, string Month, string Day, string Hour, string Minute, string Second);

    static readonly DateSigns Han = new("年", "月", "日", "時时", "分", "秒"), Hangul = new("년", "월", "일", "시", "분", "초");

    DateSigns? PartSigns => Region is not { } region ? null
        : region.Name.StartsWith("ja", StringComparison.Ordinal) || region.Name.StartsWith("zh", StringComparison.Ordinal) ? Han
        : region.Name.StartsWith("ko", StringComparison.Ordinal) ? Hangul : null;

    /// <summary>The eras a year may count from, by what stands before it: the year before the first one of each.</summary>
    static readonly (string Region, string Name, int Before)[] Eras =
    [
        ("ja", "明治", 1867), ("ja", "大正", 1911), ("ja", "昭和", 1925), ("ja", "平成", 1988), ("ja", "令和", 2018),
        ("zh-TW", "中華民國", 1911), ("zh-TW", "民國", 1911),
    ];

    /// <summary>The same for the letters of Japan's eras, before a date of numbers alone: "R8.1.2", "h30/5/1".</summary>
    static readonly (char Letter, int Before)[] EraLetters = [('M', 1867), ('T', 1911), ('S', 1925), ('H', 1988), ('R', 2018)];

    bool TryParseSigned(ReadOnlySpan<char> text, bool date1904, int currentYear, out double number, out EntryShape shape)
    {
        number = 0;
        shape = EntryShape.None;
        if (PartSigns is not { } signs)
            return false;
        var rest = text;
        var dated = Letters(ref rest, out var year, out var month, out var day);
        if (dated)
            shape = EntryShape.EraDate;
        else
        {
            var era = Era(ref rest);
            var hasYear = era != 0 && First(ref rest, signs.Year) ? (year = 1) > 0 : Part(ref rest, signs.Year, 4, out year, out var digits) && (era != 0 || digits is 2 or 4);
            if (era != 0 && !hasYear)
                return false;
            if (era != 0)
                year += era;
            else if (hasYear && year < 100 && !Year(year.ToString("00", CultureInfo.InvariantCulture), out year))
                return false;
            var hasMonth = Part(ref rest, signs.Month, 2, out month, out _);
            var hasDay = hasMonth && Part(ref rest, signs.Day, 2, out day, out _);
            if (hasYear && !hasMonth || hasMonth && !hasYear && !hasDay || era != 0 && !hasDay)
                return false;
            dated = hasMonth;
            if (dated)
            {
                shape = era != 0 ? EntryShape.EraSigned : !hasYear ? EntryShape.SignedDay : hasDay ? EntryShape.SignedDate : EntryShape.SignedMonth;
                if (!hasYear)
                    year = currentYear;
                if (!hasDay)
                    day = 1;
            }
        }
        if (dated && !Day(year, month, day, date1904, out number))
            return false;
        rest = rest.TrimStart(' ');
        if (rest.Length == 0)
            return dated;

        // A time behind the date, or alone; a word for the half of the day stands before it, and behind one of numbers alone.
        ReadOnlySpan<char> half = default;
        var second = false;
        if (HalfWord(rest, out second) is > 0 and var length)
        {
            half = rest[..length];
            rest = rest[length..].TrimStart(' ');
        }
        if (Part(ref rest, signs.Hour, 2, out var hours, out _))
        {
            if (!Part(ref rest, signs.Minute, 2, out var minutes, out _) || minutes > 59)
                return false;
            var timed = Part(ref rest, signs.Second, 2, out var seconds, out _);
            if (rest.Length > 0 || seconds > 59 || hours > (half.Length > 0 ? 12 : 23))
                return false;
            if (half.Length > 0)
                hours = hours % 12 + (second ? 12 : 0);
            number += (hours * 3600.0 + minutes * 60 + seconds) / 86400;
            shape = dated ? EntryShape.DateTime : half.Length > 0 ? (timed ? EntryShape.SignedHalfSeconds : EntryShape.SignedHalf) : timed ? EntryShape.SignedTimeSeconds : EntryShape.SignedTime;
            return true;
        }
        if (!dated || !rest.Contains(':') || !TryParseTime(rest, half, second, out var fraction, out _))
            return false;
        number += fraction;
        shape = EntryShape.DateTime;
        return true;

        // The first year of an era has a name of its own.
        static bool First(ref ReadOnlySpan<char> rest, string sign)
        {
            if (rest.Length < 2 || rest[0] != '元' || rest[1] != sign[0])
                return false;
            rest = rest[2..];
            return true;
        }
    }

    /// <summary>Reads some digits and one of the signs behind them, blanks before the digits; leaves the text as it is where there is no such thing.</summary>
    static bool Part(ref ReadOnlySpan<char> rest, string sign, int most, out int value, out int digits)
    {
        (value, digits) = (0, 0);
        var text = rest.TrimStart(' ');
        while (digits < text.Length && digits <= most && char.IsAsciiDigit(text[digits]))
            value = value * 10 + text[digits++] - '0';
        if (digits == 0 || digits > most || digits == text.Length || !sign.Contains(text[digits]))
        {
            value = 0;
            return false;
        }
        rest = text[(digits + 1)..];
        return true;
    }

    /// <summary>The year before the first one of the era a text begins with; 0 for none.</summary>
    int Era(ref ReadOnlySpan<char> rest)
    {
        foreach (var (region, name, before) in Eras)
        {
            if (Region!.Name.StartsWith(region, StringComparison.Ordinal) && rest.StartsWith(name, StringComparison.Ordinal))
            {
                rest = rest[name.Length..];
                return before;
            }
        }
        return 0;
    }

    /// <summary>A date whose year counts from an era its letter names, points, slashes or hyphens between its parts.</summary>
    bool Letters(ref ReadOnlySpan<char> rest, out int year, out int month, out int day)
    {
        (year, month, day) = (0, 0, 0);
        if (rest.Length < 6 || !Region!.Name.StartsWith("ja", StringComparison.Ordinal))
            return false;
        var letter = char.ToUpperInvariant(rest[0]);
        var before = Array.Find(EraLetters, e => e.Letter == letter).Before;
        var end = rest.IndexOf(' ');
        var date = end < 0 ? rest[1..] : rest[1..end];
        Span<Range> places = stackalloc Range[4];
        if (before == 0 || date.SplitAny(places, "./-") != 3 || !Small(date[places[0]], out year) || year == 0 || !Small(date[places[1]], out month) || !Small(date[places[2]], out day))
            return false;
        year += before;
        rest = end < 0 ? default : rest[end..];
        return true;
    }

    /// <summary>How long the word for a half of the day is that a text begins with, and whether it is the second; 0 for none.</summary>
    int HalfWord(ReadOnlySpan<char> text, out bool second)
    {
        second = text.StartsWith(Region!.Names.Pm, StringComparison.Ordinal);
        return second ? Region.Names.Pm.Length : text.StartsWith(Region.Names.Am, StringComparison.Ordinal) ? Region.Names.Am.Length : 0;
    }

    /// <summary>The format a date or a time typed with these signs brings; null for what was typed otherwise.</summary>
    string? SignedFormat(EntryShape shape)
    {
        if (shape < EntryShape.SignedDate)
            return null;
        var korean = ReferenceEquals(PartSigns, Hangul);
        return shape switch
        {
            EntryShape.SignedDate => Words.BuiltIn[31],
            EntryShape.SignedMonth => korean ? "yyyy\"년\" mm\"월\"" : "yyyy\"年\"m\"月\"",
            EntryShape.SignedDay => korean ? "mm\"월\" dd\"일\"" : "m\"月\"d\"日\"",
            EntryShape.SignedTime => Words.BuiltIn[32],
            EntryShape.SignedTimeSeconds => Words.BuiltIn[33],
            // Only the Chinese formats have the halves of the day.
            EntryShape.SignedHalf => Words.BuiltIn[Region!.Name.StartsWith("zh", StringComparison.Ordinal) ? 34 : 32],
            EntryShape.SignedHalfSeconds => Words.BuiltIn[Region!.Name.StartsWith("zh", StringComparison.Ordinal) ? 35 : 33],
            EntryShape.EraDate => Words.BuiltIn[27],
            _ => Words.BuiltIn[28],
        };
    }
}
