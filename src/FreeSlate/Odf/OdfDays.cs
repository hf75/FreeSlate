using System.Globalization;
using FreeSlate.Xlsx;

namespace FreeSlate.Odf;

/// <summary>
/// How LibreOffice writes days and times nobody gave a format, in the language of the reader (measured for all it knows): "05.01.20", "13:45:10" and
/// "04.03.21 05:06" in German, "01/05/20", "01:45:10 PM" and "03/04/21 05:06 AM" in English. Every part has two digits; the order of the parts and the
/// sign between them are the region's, and clocks go from 0 to 23, but for the languages named here. Those with a calendar or digits of their own are
/// written with the usual ones.
/// </summary>
static class OdfDays
{
    public static string Day(DateTime day, Culture culture) => Written(day, Own(culture.RegionName).Day ?? Usual(culture));

    /// <summary>A time with its seconds.</summary>
    public static string Time(TimeSpan time, Culture culture) =>
        Written(new DateTime(1, 1, 1, Math.Abs(time.Hours), Math.Abs(time.Minutes), Math.Abs(time.Seconds)), IsTwelve(culture.RegionName) || culture.RegionName is "hr-HR" or "fr-TG" ? "hh:mm:ss tt" : "HH:mm:ss");

    /// <summary>A day with its time, which says no seconds.</summary>
    public static string Moment(DateTime moment, Culture culture)
    {
        var (day, own) = Own(culture.RegionName);
        return Written(moment, own ?? (day ?? Usual(culture)).Replace("yyyy", "yy", StringComparison.Ordinal) + (IsTwelve(culture.RegionName) ? " hh:mm tt" : " HH:mm"));
    }

    static string Written(DateTime moment, string code) => moment.ToString(code, CultureInfo.InvariantCulture);

    /// <summary>Whether a language counts its hours from one to twelve: far fewer do than Windows says.</summary>
    static bool IsTwelve(string region) => region is "en-US" or "en-BZ" or "en-PH" or "en-TT" or "en-ZW" or "mk-MK";

    /// <summary>The parts of a day in the order of the region, with its sign between them.</summary>
    static string Usual(Culture culture)
    {
        var code = culture.Words.BuiltIn[14];
        var sign = code.FirstOrDefault(c => c is '/' or '.' or '-', '/') is var said && said == '/' ? culture.Words.DateSeparator : said;
        return string.Join($"'{sign}'", code.Where(c => c is 'd' or 'm' or 'y').Distinct().Select(c => c switch { 'd' => "dd", 'm' => "MM", _ => "yy" }));
    }

    /// <summary>The languages that write a day, or a day with its time, in a way of their own; null for a moment that is the day with a short year and the time behind it.</summary>
    static (string? Day, string? Moment) Own(string region) => region switch
    {
        "cs-CZ" or "it-CH" or "nb-NO" or "nn-NO" or "sk-SK" or "tr-TR" => ("dd.MM.yyyy", null),
        "et-EE" => ("dd.MM.yyyy", "HH:mm dd.MM.yy"),
        "pl-PL" => ("d.MM.yyyy", "yyyy-MM-dd HH:mm"),
        "bg-BG" => ("d.MM.yyyy г.", "d.MM.yyyy г., H:mm ч."),
        "sv-FI" => ("dd.MM.yy", null),
        "it-IT" => ("dd/MM/yyyy", "dd/MM/yyyy HH:mm"),
        "es-CR" => (null, "d/MM/yyyy HH:mm"),
        "en-IN" or "es-CL" or "es-PA" or "es-PR" or "fr-BE" or "hy-AM" or "ka-GE" => ("dd/MM/yy", null),
        "en-BZ" or "en-TT" or "en-ZW" => ("MM/dd/yy", null),
        "en-GH" or "en-NA" => ("yy/MM/dd", null),
        "bn-BD" or "bn-IN" or "gu-IN" or "hi-IN" or "kn-IN" or "ml-IN" or "mr-IN" or "pa-IN" or "pt-MZ" or "pt-PT" or "ta-IN" or "te-IN" => ("dd-MM-yyyy", null),
        "pt-AO" => ("dd-MM-yy", null),
        "hu-HU" or "lt-LT" or "sv-SE" => ("yyyy-MM-dd", null),
        "en-CA" or "fr-CA" => ("yyyy-MM-dd", "yyyy-MM-dd HH:mm"),
        "af-ZA" or "en-ZA" => ("yyyy-MM-dd", "yyyy-MM-dd HH:mm:ss"),
        "en-DK" => ("yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm"),
        "ja-JP" => ("M月d日", "yyyy/M/d H:mm"),
        "ko-KR" => ("yyyy년 M월 d일", "yyyy년 M월 d일 H시 m분 s초"),
        "zh-CN" => ("yy年M月d日", "yyyy/MM/dd HH:mm:ss"),
        "zh-HK" => (null, "yyyy年M月d日 HH時mm分ss秒"),
        "zh-MO" => ("yyyy年M月d日", "yyyy年M月d日 HH時mm分ss秒"),
        "zh-SG" => ("yy/M/d", "yy年M月d日HH时mm分"),
        "zh-TW" => ("yyyy/M/d", "yyyy年M月d日 HH時mm分"),
        _ => (null, null),
    };
}
