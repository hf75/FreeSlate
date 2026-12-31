using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Pdf;

/// <summary>Tells which texts are numbers, dates and times. A text is one if there is a format in which a number shows the very same signs. How the numbers of
/// a document are written is learned from those that leave no doubt.</summary>
sealed partial class CellNumbers
{
    /// <summary>What the texts of a document, or of a sheet, say about how numbers are written in it.</summary>
    struct Votes
    {
        internal int Comma, Point, DayFirst, MonthFirst, Full, Bare;
    }

    readonly string language;
    readonly Culture? given;
    readonly Votes all;
    Votes own;
    readonly Dictionary<string,(double Value,string Code)?> known = [];
    // What parts thousands in the number that was read last.
    char parting = ',';
    readonly Dictionary<string,NumberFormat> formats = [];

    /// <param name="language">The language of the document, or an empty string.</param>
    /// <param name="culture">The country whose numbers and dates it has, if that is known.</param>
    internal CellNumbers(IEnumerable<string> texts,string language,CultureInfo? culture)
    {
        (this.language,given) = (culture?.Name ?? language,culture == null ? null : Culture.Get(culture.Name));
        all = Count(texts);
        own = all;
    }

    /// <summary>What follows is on one sheet, whose numbers can be written in another way than most of the document's.</summary>
    internal void Enter(IEnumerable<string> texts)
    {
        own = Count(texts);
        known.Clear();
    }

    static Votes Count(IEnumerable<string> texts)
    {
        var votes = new Votes();
        foreach (string text in texts)
        {
            if (text.Length > 40) continue;
            if (Day().Match(text) is { Success:true } day)
            {
                int a = int.Parse(day.Groups[1].Value,CultureInfo.InvariantCulture), b = int.Parse(day.Groups[3].Value,CultureInfo.InvariantCulture);
                if (a is > 12 and < 32 && b < 13) votes.DayFirst++;
                if (b is > 12 and < 32 && a < 13) votes.MonthFirst++;
                foreach (string part in new[] { day.Groups[1].Value,day.Groups[3].Value })
                    if (part[0] == '0') votes.Full++;
                    else if (part.Length == 1) votes.Bare++;
                continue;
            }
            if (Core().Match(text) is not { Success:true, Value:var core }) continue;
            int comma = core.LastIndexOf(','), point = core.LastIndexOf('.');
            if (comma < 0 && point < 0) continue;
            if (comma >= 0 && point >= 0)
            {
                // The last one of them is there only once.
                if (comma > point && core.IndexOf(',') == comma) votes.Comma += 2;
                if (point > comma && core.IndexOf('.') == point) votes.Point += 2;
                continue;
            }
            char sign = comma >= 0 ? ',' : '.';
            string[] parts = core.Split(sign);
            bool grouped = parts.Skip(1).All(p => p.Length == 3) && parts[0].Length is > 0 and < 4 && parts[0][0] != '0';
            if (parts.Length > 2 && !grouped || parts.Length == 2 && grouped) continue;
            if (grouped == (sign == '.')) votes.Comma++;
            else votes.Point++;
        }
        return votes;
    }

    // Whether decimals stand behind a comma.
    bool Comma()
    {
        if (given != null) return given.DecimalSeparator == ',';
        if (own.Comma+own.Point > 0 && Math.Max(own.Comma,own.Point) >= 4*Math.Min(own.Comma,own.Point)) return own.Comma > own.Point;
        if (all.Comma != all.Point) return all.Comma > all.Point;
        return language.Length > 1 && Culture.Get(language).DecimalSeparator == ',';
    }

    // Whether the day stands before the month. None if nothing tells it. With points between them it does as long as no date says something else.
    bool? DayFirst(char between)
    {
        if (given != null) return given.DayFirst;
        if (own.DayFirst != own.MonthFirst && (own.DayFirst == 0 || own.MonthFirst == 0)) return own.DayFirst != 0;
        if (all.DayFirst != all.MonthFirst && (all.DayFirst == 0 || all.MonthFirst == 0)) return all.DayFirst != 0;
        return between == '.' ? true : all.DayFirst+all.MonthFirst == 0 && language.Length > 1 ? Culture.Get(language).DayFirst : null;
    }

    // Whether days and months have two digits where one would do.
    bool Full() => own.Full+own.Bare != 0 ? own.Full >= own.Bare : all.Full >= all.Bare && all.Full != 0;

    /// <summary>The number that a text shows, and the code of the format in which it looks like that, in the notation of files. "General" is none of its own.</summary>
    internal (double Value,string Code)? Read(string text)
    {
        // Excel fills the room between a currency and its number with spaces.
        text = Room().Replace(Plain(text),"\t");
        if (text.Length is 0 or > 40) return null;
        if (known.TryGetValue(text,out var before)) return before;
        if (!text.Any(char.IsAsciiDigit)) return known[text] = Nothing(text);
        var found = Number(text);
        // "h:mm" alone is one of the formats that look different in each language of Excel.
        if (found == null && (Time(text) ?? Date(text)) is var (at,look)) found = (at,look+";@");
        if (found is var (value,code) && code != "General")
        {
            if (!formats.TryGetValue(code,out var format))
            {
                if (!NumberFormat.TryParse(code,out format)) found = null;
                else formats[code] = format;
            }
            // Only what is shown exactly as before is the same.
            char point = Comma() ? ',' : '.';
            if (format != null && Plain(format.Format(CellValue.From(value),Culture.English(point,parting == point ? point == ',' ? '.' : ',' : parting)).Text) != text.Replace("\t","",StringComparison.Ordinal)) found = null;
        }
        return known[text] = found;
    }

    /// <summary>Whether a text is nothing but the sign of a currency.</summary>
    internal static bool Currency(string text) => Coin().IsMatch(text.AsSpan().Trim());

    /// <summary>Whether a text can be the amount behind it.</summary>
    internal static bool Amount(string text) => text.AsSpan().Trim() is var own && (own is "-" or "\u2013" or "\u2014" || Figure().IsMatch(own));

    /// <summary>The same format with a sign between the thousands.</summary>
    internal static string Parted(string code) => code == "General" ? "#,##0" : code.AsSpan().IndexOfAny("%E@[") >= 0 ? code : Whole().Replace(code,"#,##0");

    /// <summary>The same format with brackets around what is less than nothing. What is not leaves the room of one.</summary>
    internal static string Bracketed(string code)
    {
        if (code == "General") code = "0";
        if (code.AsSpan().IndexOfAny("@[") >= 0) return code;
        int parts = code.IndexOf(';');
        return parts < 0 ? $"{code}_);\\({code}\\)" : code.IndexOf(';',parts+1) < 0 && code.EndsWith("\\)",StringComparison.Ordinal) ? $"{code[..parts]}_){code[parts..]}" : code;
    }

    // In accounts a line stands for nothing: "$    -".
    static (double,string)? Nothing(string text)
    {
        if (Dash().Match(text) is not { Success:true } match) return null;
        string before = match.Groups["before"].Value, behind = match.Groups["behind"].Value;
        if ((before+behind).Trim().Length == 0) return null;
        string sign = before.Length == 0 ? "* " : $"\"{before}\"* ", end = behind.Length == 0 ? "" : $"\\ \"{behind}\"";
        return (0,$"{sign}#,##0.00{end};\\-{sign}#,##0.00{end};{sign}\"-\"{end}");
    }

    static string Plain(string text)
    {
        var result = new StringBuilder();
        foreach (char c in text.Trim())
            result.Append(c is '\u00a0' or '\u202f' or '\u2009' ? ' ' : c is '\u2212' || c == '\u2013' && result.Length is var at && at+1 < text.Length && char.IsAsciiDigit(text[at+1]) ? '-' : c == '\u2019' ? '\'' : c);
        return result.ToString();
    }

    // 1.234,56 with signs before it and behind it: a currency, percent, a minus or a plus, or brackets for less than nothing.
    (double,string)? Number(string text)
    {
        if (Written().Match(text) is not { Success:true } match) return null;
        string before = match.Groups["before"].Value, core = match.Groups["core"].Value, behind = match.Groups["behind"].Value, power = match.Groups["power"].Value;
        char point = Comma() ? ',' : '.', group = Comma() ? '.' : ',';
        string[] halves = core.Split(point);
        if (halves.Length > 2 || halves[0].Length+(halves.Length > 1 ? halves[1].Length : 0) == 0 || halves.Length == 2 && !halves[1].All(char.IsAsciiDigit)) return null;
        // Other signs that part thousands: a space or, in Switzerland, an apostrophe. Excel shows the one its user has chosen.
        var whole = halves[0];
        char? parted = whole.Contains(group) ? group : whole.Contains('\'') ? '\'' : whole.Contains(' ') ? ' ' : null;
        parting = parted ?? group;
        // Two numbers beside each other look like that as well.
        if (parted == ' ' && halves.Length == 1 && whole.Count(c => c == ' ') == 1 && !(language.Length > 1 && Culture.IsBlank(Culture.Get(language).GroupSeparator))) return null;
        if (parted is char sign)
        {
            string[] parts = whole.Split(sign);
            if (parts[0].Length is 0 or > 3 || parts[0][0] == '0' || parts.Skip(1).Any(p => p.Length != 3) || parts.Any(p => !p.All(char.IsAsciiDigit))) return null;
            whole = string.Concat(parts);
        }
        else if (!whole.All(char.IsAsciiDigit)) return null;
        if (whole.Length > 1 && whole[0] == '0') return null;
        string digits = whole+(halves.Length > 1 ? halves[1] : "");
        if (digits.TrimStart('0').Length > 15) return null;
        // What stands around it: less than nothing is told once.
        bool open = before.StartsWith('(') || before.EndsWith('('), closed = behind.StartsWith(')') || behind.EndsWith(')');
        if (open != closed || before.Count(c => c == '(')+behind.Count(c => c == ')') > 2) return null;
        int signs = (before+behind).Count(c => c is '-' or '+');
        bool plus = before.Contains('+');
        if (signs+(open ? 1 : 0) > 1 || behind.Contains('+')) return null;
        // "+49 170 1234567" is no number.
        if (plus && parted == ' ') return null;
        bool less = open || signs == 1 && !plus, percent = behind.Contains('%');
        if (!decimal.TryParse(whole.Length == 0 ? "0" : whole,NumberStyles.None,CultureInfo.InvariantCulture,out decimal full)) return null;
        decimal value = halves.Length > 1 && halves[1].Length != 0 ? decimal.Parse((whole.Length == 0 ? "0" : whole)+"."+halves[1],CultureInfo.InvariantCulture) : full;
        if (percent) value /= 100;
        double result = (double)value;
        string body = (parted != null ? "#,##0" : whole.Length == 0 ? "" : "0")+(halves.Length > 1 ? "."+new string('0',halves[1].Length) : "");
        if (power.Length != 0)
        {
            if (percent || !double.TryParse(value.ToString(CultureInfo.InvariantCulture)+power,NumberStyles.Float,CultureInfo.InvariantCulture,out result)) return null;
            string exponent = power.TrimStart('E','e','+','-');
            body += (power.Contains('+') || power.Contains('-') ? "E+" : "E-")+new string('0',exponent.Length);
        }
        if (less) result = -result;
        string positive = Literal(before,true)+body+Literal(behind,true), negative = Literal(before,false)+body+Literal(behind,false);
        if (positive == "0" && !open && !plus) return (result,digits.Length > 11 ? "0" : "General");
        // Excel writes a minus before everything by itself.
        if (plus) return (result,$"{negative};{negative.Replace("\\+","\\-")};{positive}");
        return (result,less && negative != "\\-"+positive ? $"{positive};{negative}" : positive);

        static string Literal(string text,bool plain)
        {
            var result = new StringBuilder();
            foreach (Match part in Signs().Matches(text))
            {
                string own = part.Value;
                if (own is "%") result.Append('%');
                else if (own is "-" or "+" or "(" or ")")
                {
                    if (!plain) result.Append('\\').Append(own);
                }
                // The room between a sign at the left edge of the cell and the number at its right edge.
                else if (own == "\t") result.Append("* ");
                else if (own == " ") result.Append("\\ ");
                else result.Append('"').Append(own).Append('"');
            }
            return result.ToString();
        }
    }

    // 09:57, 9:57:18, 1:30 PM.
    static (double,string)? Time(string text)
    {
        if (Clock().Match(text) is not { Success:true, Index:0 } match) return null;
        return Clocked(match) is var (value,code) ? (value,code) : null;
    }

    static (double,string)? Clocked(Match match)
    {
        string hours = match.Groups["h"].Value, seconds = match.Groups["s"].Value, half = match.Groups["half"].Value;
        int h = int.Parse(hours,CultureInfo.InvariantCulture), m = int.Parse(match.Groups["m"].Value,CultureInfo.InvariantCulture), s = seconds.Length == 0 ? 0 : int.Parse(seconds,CultureInfo.InvariantCulture);
        if (m > 59 || s > 59 || half.Length != 0 && h is 0 or > 12) return null;
        bool long_ = h > 23;
        string code = (long_ ? "[h]" : hours.Length == 2 && (hours[0] == '0' || half.Length == 0) ? "hh" : "h")+":mm"+(seconds.Length != 0 ? ":ss" : "");
        if (half.Length != 0)
        {
            h = h%12+(half.Contains('P') || half.Contains('p') ? 12 : 0);
            code += (match.Groups["gap"].Value.Length != 0 ? " " : "")+"AM/PM";
        }
        return ((h*3600+m*60+s)/86400d,code);
    }

    // A date, with a time behind it or without.
    (double,string)? Date(string text)
    {
        double time = 0;
        string clock = "";
        if (Clock(text) is { } match)
        {
            if (Clocked(match) is not var (value,code) || value >= 1) return null;
            string between = text[(match.Index-1)..match.Index];
            (time,clock) = (value,"\\"+between+code);
            text = text[..(match.Index-1)].TrimEnd(' ',',');
            if (text.Length != 0 && match.Index-1 > text.Length) return null;
        }
        // Digits, words, and what is between them.
        string[] parts = [.. Pieces().Matches(text).Select(m => m.Value)];
        if (parts.Length is < 5 or > 9) return Months(parts) is var (first,named) && clock.Length == 0 ? (first,named) : null;
        int[] numbers = [.. Enumerable.Range(0,parts.Length).Where(i => char.IsAsciiDigit(parts[i][0]))], words = [.. Enumerable.Range(0,parts.Length).Where(i => char.IsLetter(parts[i][0]))];
        if (words.Length == 0)
        {
            if (numbers.Length != 3 || parts.Length != 5 || parts[1] != parts[3] || parts[1] is not ("." or "/" or "-")) return null;
            char sign = parts[1][0];
            int[] order = parts[0].Length == 4 ? [2,1,0] : DayFirst(sign) is bool first ? first ? [0,1,2] : [1,0,2] : [];
            // The same number for both leaves no doubt.
            if (order.Length == 0 && parts[0] == parts[2]) order = [0,1,2];
            if (order.Length == 0) return null;
            string day = parts[2*order[0]], month = parts[2*order[1]], year = parts[2*order[2]];
            if (Serial(day,month,year) is not { } date) return null;
            bool full = day[0] == '0' || month[0] == '0' || day.Length == 2 && month.Length == 2 && Full();
            var codes = new string[3];
            (codes[order[0]],codes[order[1]],codes[order[2]]) = (full ? "dd" : "d",full ? "mm" : "m",year.Length == 4 ? "yyyy" : "yy");
            string between = sign == '-' ? "-" : "\\"+sign;
            return (date+time,string.Join(between,codes)+clock);
        }
        if (numbers.Length != 2 || words.Length > 2) return null;
        foreach (var (names,tag) in Languages())
        {
            int name = words[^1], month = Name(names.Months,names.MonthsOfDay,parts[name]), little = month < 0 ? Name(names.ShortMonths,names.ShortMonthsOfDay,parts[name]) : -1;
            if (month < 0 && little < 0) continue;
            int weekday = -1, brief = -1;
            if (words.Length == 2)
            {
                (weekday,brief) = (Array.FindIndex(names.Days,d => Same(d,parts[words[0]])),Array.FindIndex(names.ShortDays,d => Same(d,parts[words[0]])));
                if (weekday < 0 && brief < 0 || words[0] != 0) continue;
            }
            int year = parts[numbers[0]].Length == 4 ? numbers[0] : numbers[1], day = year == numbers[0] ? numbers[1] : numbers[0];
            if (Serial(parts[day],Math.Max(month,little)+1+"",parts[year]) is not { } date) continue;
            var code = new StringBuilder(tag);
            for (int i = 0; i < parts.Length; i++)
                if (i == name) code.Append(month >= 0 ? "mmmm" : "mmm");
                else if (i == year) code.Append(parts[i].Length == 4 ? "yyyy" : "yy");
                else if (i == day) code.Append(parts[i][0] == '0' || parts[i].Length == 2 && int.Parse(parts[i],CultureInfo.InvariantCulture) > 9 && Full() ? "dd" : "d");
                else if (words.Length == 2 && i == words[0]) code.Append(weekday >= 0 ? "dddd" : "ddd");
                else foreach (char c in parts[i]) code.Append(c == '-' ? "-" : "\\"+c);
            return (date+time,code+clock);
        }
        return null;

        static Match? Clock(string text) => CellNumbers.Clock().Matches(text) is { Count:1 } found && found[0] is { Index:>5 } at && at.Index+at.Length == text.Length && text[at.Index-1] is ' ' or 'T' ? found[0] : null;
    }

    // January 2016.
    (double,string)? Months(string[] parts)
    {
        if (parts.Length != 3 || !char.IsLetter(parts[0][0]) || parts[2].Length != 4 || !char.IsAsciiDigit(parts[2][0])) return null;
        foreach (var (names,tag) in Languages())
        {
            int month = Array.FindIndex(names.Months,m => Same(m,parts[0])), little = month < 0 ? Array.FindIndex(names.ShortMonths,m => Same(m,parts[0])) : -1;
            if (month < 0 && little < 0 || Serial("1",Math.Max(month,little)+1+"",parts[2]) is not { } date) continue;
            return (date,tag+(month >= 0 ? "mmmm" : "mmm")+string.Concat(parts[1].Select(c => c == '-' ? "-" : "\\"+c))+"yyyy");
        }
        return null;
    }

    static int Name(string[] names,string[] beside,string word) => Array.FindIndex(names,m => Same(m,word)) is >= 0 and var found ? found : Array.FindIndex(beside,m => Same(m,word));

    static bool Same(string a,string b) => a.TrimEnd('.').Equals(b,StringComparison.OrdinalIgnoreCase);

    List<(DateNames,string)>? languages;

    // The languages in which months can be named, that of the document first.
    List<(DateNames,string)> Languages()
    {
        if (languages != null) return languages;
        languages = [];
        foreach (string name in new[] { language,"en-US","de-DE","fr-FR","es-ES","it-IT","pt-PT","nl-NL","sv-SE","da-DK","nb-NO","fi-FI","pl-PL","cs-CZ","hu-HU","ro-RO","tr-TR","ru-RU","uk-UA","el-GR" })
            if (name.Length != 0 && LanguageDates.Number(name) is > 0 and var number && LanguageDates.Of(number) is { } names) languages.Add((names,$"[$-{number:X}]"));
        return languages;
    }

    // The number of a day, counted as Excel does. Years of two digits are those from 1930 to 2029.
    static double? Serial(string day,string month,string year)
    {
        if (!int.TryParse(day,CultureInfo.InvariantCulture,out int d) || !int.TryParse(month,CultureInfo.InvariantCulture,out int m) || !int.TryParse(year,CultureInfo.InvariantCulture,out int y) || year.Length is not (2 or 4) || day.Length > 2 || month.Length > 2) return null;
        if (year.Length == 2) y += y < 30 ? 2000 : 1900;
        if (m is < 1 or > 12 || y is < 1901 or > 9999 || d < 1 || d > DateTime.DaysInMonth(y,m)) return null;
        return (new DateTime(y,m,d)-new DateTime(1899,12,30)).TotalDays;
    }

    /// <summary>Whether it is the address of a computer: 192.168.0.1. Some of them look like large numbers.</summary>
    internal static bool Address(string text) => Host().IsMatch(text);

    /// <summary>Whether a text looks like a number, so that Excel would make one of it as soon as somebody edits it.</summary>
    internal static bool Alike(string text) => Numeric().IsMatch(Plain(text));

    [GeneratedRegex(" {3,}")]
    private static partial Regex Room();
    [GeneratedRegex(@"^(\d{1,2})([./-])(\d{1,2})\2(\d{4}|\d{2})(?!\d)")]
    private static partial Regex Day();
    // Digits with the signs between them.
    [GeneratedRegex(@"(?<![\d.,])\d*(?:[.,]\d+)+(?![\d.,]*\d)")]
    private static partial Regex Core();
    [GeneratedRegex(@"^(?<before>(?:[-+(]|\p{Sc}|(?:US|HK|NZ|C|A|R)\$|EUR|USD|GBP|CHF|JPY|CNY|SEK|NOK|DKK|PLN|CZK|HUF|RON|TRY|RUB|UAH|CAD|AUD|NZD|HKD|SGD|INR|BRL|ZAR|MXN|KRW|ILS|THB|Fr\.|kr\.?| )*(?:(?<=\S)\t *(?:[-+(]|\p{Sc})*)?)(?<core>\d[\d.,' ]*\d|[.,]?\d+|\d)(?<power>[Ee][-+]?\d{1,3})?(?<behind>(?:[-)%]|°[CF]?|\p{Sc}|EUR|USD|GBP|CHF|JPY|CNY|SEK|NOK|DKK|PLN|CZK|HUF|RON|TRY|RUB|UAH|CAD|AUD|NZD|HKD|SGD|INR|BRL|ZAR|MXN|KRW|ILS|THB|Fr\.|kr\.?|zł|Kč|Ft| )*)$")]
    private static partial Regex Written();
    [GeneratedRegex(@"US\$|HK\$|NZ\$|[CAR]\$|\p{Sc}|EUR|USD|GBP|CHF|JPY|CNY|SEK|NOK|DKK|PLN|CZK|HUF|RON|TRY|RUB|UAH|CAD|AUD|NZD|HKD|SGD|INR|BRL|ZAR|MXN|KRW|ILS|THB|Fr\.|kr\.?|zł|Kč|Ft|°[CF]?|.",RegexOptions.Singleline)]
    private static partial Regex Signs();
    [GeneratedRegex(@"^(?:(?<before>\p{Sc}|[A-Z]{3})\t *)?-(?: *(?<behind>\p{Sc}|[A-Z]{3}))?$")]
    private static partial Regex Dash();
    [GeneratedRegex(@"(?<![\d:.,])(?<h>\d{1,3}):(?<m>\d{2})(?::(?<s>\d{2}))?(?:(?<gap> ?)(?<half>[AP]M))?$",RegexOptions.IgnoreCase)]
    private static partial Regex Clock();
    [GeneratedRegex(@"\d+|\p{L}+|[^\d\p{L}]+")]
    private static partial Regex Pieces();
    [GeneratedRegex(@"(?<![#0.,])0(?=[.;\\_ ""]|$)")]
    private static partial Regex Whole();
    [GeneratedRegex(@"^(?:\p{Sc}|(?:US|HK|NZ|[CAR])\$)$")]
    private static partial Regex Coin();
    [GeneratedRegex(@"^[-+(\u2212]*[.,]?\d[\d.,' ]*\)?$")]
    private static partial Regex Figure();
    [GeneratedRegex(@"^\s*(?:25[0-5]|2[0-4]\d|1?\d?\d)(?:\.(?:25[0-5]|2[0-4]\d|1?\d?\d)){3}\s*$")]
    private static partial Regex Host();
    [GeneratedRegex(@"^[-+(]?\d[\d.,/:-]*\)?$")]
    private static partial Regex Numeric();
}
