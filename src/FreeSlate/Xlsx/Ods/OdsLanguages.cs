using System.Globalization;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Languages as OpenDocument names them (number:language and number:country: "de" and "DE") and as Excel's number
/// formats number them ([$-407], [$€-1809]): the Windows language identifiers (MS-LCID). A format of a language that is
/// not here goes without one.
/// </summary>
static class OdsLanguages
{
    static readonly Dictionary<string, int> numbers = Build();

    /// <summary>The number of a language of a country ("en", "IE": 0x1809); 0 where there is none.</summary>
    public static int Number(string? language, string? country)
    {
        if (string.IsNullOrEmpty(language))
            return 0;
        var key = string.IsNullOrEmpty(country) ? language.ToLowerInvariant() : language.ToLowerInvariant() + "-" + country.ToUpperInvariant();
        return numbers.TryGetValue(key, out var number) ? number : 0;
    }

    /// <summary>The language and country of a number (0x1809: "en", "IE"); null where it is none of the table's.</summary>
    public static (string Language, string? Country)? Name(int number)
    {
        foreach (var (key, value) in numbers)
        {
            if (value != number)
                continue;
            var dash = key.IndexOf('-');
            return dash < 0 ? (key, null) : (key[..dash], key[(dash + 1)..]);
        }
        return null;
    }

    /// <summary>The number of a calendar a date names (number:calendar) as the high part of Excel's [$-xxyyyy]: 1 gregorian, 3 Japanese eras and so on.</summary>
    public static int Calendar(string? calendar) => calendar switch
    {
        "gregorian" => 0x01,
        "gengou" => 0x03,
        "ROC" => 0x04,
        "hanja_yoil" or "hanja" => 0x05,
        "hijri" => 0x06,
        "buddhist" => 0x07,
        "jewish" => 0x08,
        _ => 0,
    };

    /// <summary>The name of a calendar a tag numbers; null for those OpenDocument has none for.</summary>
    public static string? CalendarName(int calendar) => calendar switch
    {
        0x01 => "gregorian",
        0x03 => "gengou",
        0x04 => "ROC",
        0x05 => "hanja",
        0x06 or 0x17 => "hijri",
        0x07 => "buddhist",
        0x08 => "jewish",
        _ => null,
    };

    /// <summary>
    /// The scripts numbers can be written in, by the byte a tag names each with ([$-D000000]: D is Thai), as the digit one and the language that stand for them in
    /// a data style (the languages as LibreOffice has them, measured with those of Arabic, Persian, Thai and East Asian digits).
    /// </summary>
    static readonly (char One, string Language, string Country)[] scripts =
    [
        default, default, ('١', "ar", "SA"), ('۱', "fa", "IR"), ('१', "hi", "IN"), ('১', "bn", "IN"), ('੧', "pa", "IN"), ('૧', "gu", "IN"), ('୧', "or", "IN"), ('௧', "ta", "IN"), ('౧', "te", "IN"),
        ('೧', "kn", "IN"), ('൧', "ml", "IN"), ('๑', "th", "TH"), ('໑', "lo", "LA"), ('༡', "bo", "CN"), ('၁', "my", "MM"), ('፩', "am", "ET"), ('១', "km", "KH"), ('᠑', "mn", "MN"),
        default, default, default, default, default, default, default, ('一', "ja", "JP"), ('壱', "ja", "JP"), ('１', "ja", "JP"), ('一', "zh", "CN"), ('壹', "zh", "CN"), ('１', "zh", "CN"),
        ('一', "zh", "TW"), ('壹', "zh", "TW"), ('１', "zh", "TW"), ('一', "ko", "KR"), ('壹', "ko", "KR"), ('１', "ko", "KR"), ('일', "ko", "KR"),
    ];

    /// <summary>The digit one and the language of a script by the byte that names it; null for the common digits.</summary>
    public static (char One, string Language, string Country)? Script(int digits) => digits > 0 && digits < scripts.Length && scripts[digits].One != 0 ? scripts[digits] : null;

    /// <summary>The byte of the script a data style names (number:transliteration-format); 0 for the common digits.</summary>
    public static int Script(string? one, string? language, string? country)
    {
        if (one is not [> '9' and var digit])
            return 0;
        var found = Array.FindIndex(scripts, s => s.One == digit && s.Language == language && (s.Country == country || language != "zh"));
        return Math.Max(0, found < 0 ? Array.FindIndex(scripts, s => s.One == digit) : found);
    }

    /// <summary>A number as a format writes it after "$-": upper-case hexadecimal digits without leading zeros.</summary>
    public static string Hex(int number) => number.ToString("X", CultureInfo.InvariantCulture);

    static Dictionary<string, int> Build()
    {
        var table = new Dictionary<string, int>(StringComparer.Ordinal);
        void Add(string key, int number) => table.TryAdd(key, number);
        // Languages with the country they are written in first, as Windows numbers them.
        Add("af-ZA", 0x0436); Add("sq-AL", 0x041C); Add("am-ET", 0x045E); Add("hy-AM", 0x042B); Add("as-IN", 0x044D);
        Add("az-AZ", 0x042C); Add("eu-ES", 0x042D); Add("be-BY", 0x0423); Add("bn-IN", 0x0445); Add("bn-BD", 0x0845);
        Add("bs-BA", 0x141A); Add("br-FR", 0x047E); Add("bg-BG", 0x0402); Add("ca-ES", 0x0403); Add("co-FR", 0x0483);
        Add("hr-HR", 0x041A); Add("hr-BA", 0x101A); Add("cs-CZ", 0x0405); Add("da-DK", 0x0406); Add("dv-MV", 0x0465);
        Add("nl-NL", 0x0413); Add("nl-BE", 0x0813); Add("et-EE", 0x0425); Add("fo-FO", 0x0438); Add("fil-PH", 0x0464);
        Add("fi-FI", 0x040B); Add("fy-NL", 0x0462); Add("gl-ES", 0x0456); Add("ka-GE", 0x0437); Add("el-GR", 0x0408);
        Add("kl-GL", 0x046F); Add("gu-IN", 0x0447); Add("ha-NG", 0x0468); Add("he-IL", 0x040D); Add("hi-IN", 0x0439);
        Add("hu-HU", 0x040E); Add("is-IS", 0x040F); Add("ig-NG", 0x0470); Add("id-ID", 0x0421); Add("ga-IE", 0x083C);
        Add("xh-ZA", 0x0434); Add("zu-ZA", 0x0435); Add("ja-JP", 0x0411); Add("kn-IN", 0x044B); Add("kk-KZ", 0x043F);
        Add("km-KH", 0x0453); Add("rw-RW", 0x0487); Add("sw-KE", 0x0441); Add("ko-KR", 0x0412); Add("ky-KG", 0x0440);
        Add("lo-LA", 0x0454); Add("lv-LV", 0x0426); Add("lt-LT", 0x0427); Add("lb-LU", 0x046E); Add("mk-MK", 0x042F);
        Add("ms-MY", 0x043E); Add("ms-BN", 0x083E); Add("ml-IN", 0x044C); Add("mt-MT", 0x043A); Add("mi-NZ", 0x0481);
        Add("mr-IN", 0x044E); Add("mn-MN", 0x0450); Add("ne-NP", 0x0461); Add("nb-NO", 0x0414); Add("nn-NO", 0x0814);
        Add("no-NO", 0x0414); Add("oc-FR", 0x0482); Add("or-IN", 0x0448); Add("ps-AF", 0x0463); Add("fa-IR", 0x0429);
        Add("pl-PL", 0x0415); Add("pt-BR", 0x0416); Add("pt-PT", 0x0816); Add("pa-IN", 0x0446); Add("ro-RO", 0x0418);
        Add("ro-MD", 0x0818); Add("rm-CH", 0x0417); Add("ru-RU", 0x0419); Add("ru-MD", 0x0819); Add("se-NO", 0x043B);
        Add("sa-IN", 0x044F); Add("sr-RS", 0x281A); Add("sr-ME", 0x301A); Add("si-LK", 0x045B); Add("sk-SK", 0x041B);
        Add("sl-SI", 0x0424); Add("sv-SE", 0x041D); Add("sv-FI", 0x081D); Add("syr-SY", 0x045A); Add("tg-TJ", 0x0428);
        Add("ta-IN", 0x0449); Add("tt-RU", 0x0444); Add("te-IN", 0x044A); Add("th-TH", 0x041E); Add("bo-CN", 0x0451);
        Add("tr-TR", 0x041F); Add("tk-TM", 0x0442); Add("ug-CN", 0x0480); Add("uk-UA", 0x0422); Add("ur-PK", 0x0420);
        Add("uz-UZ", 0x0443); Add("vi-VN", 0x042A); Add("cy-GB", 0x0452); Add("wo-SN", 0x0488); Add("yo-NG", 0x046A);
        Add("zh-TW", 0x0404); Add("zh-CN", 0x0804); Add("zh-HK", 0x0C04); Add("zh-SG", 0x1004); Add("zh-MO", 0x1404);
        Add("it-IT", 0x0410); Add("it-CH", 0x0810);
        // Arabic, English, French, German and Spanish of their countries.
        Add("ar-SA", 0x0401); Add("ar-IQ", 0x0801); Add("ar-EG", 0x0C01); Add("ar-LY", 0x1001); Add("ar-DZ", 0x1401);
        Add("ar-MA", 0x1801); Add("ar-TN", 0x1C01); Add("ar-OM", 0x2001); Add("ar-YE", 0x2401); Add("ar-SY", 0x2801);
        Add("ar-JO", 0x2C01); Add("ar-LB", 0x3001); Add("ar-KW", 0x3401); Add("ar-AE", 0x3801); Add("ar-BH", 0x3C01);
        Add("ar-QA", 0x4001);
        Add("en-US", 0x0409); Add("en-GB", 0x0809); Add("en-AU", 0x0C09); Add("en-CA", 0x1009); Add("en-NZ", 0x1409);
        Add("en-IE", 0x1809); Add("en-ZA", 0x1C09); Add("en-JM", 0x2009); Add("en-BZ", 0x2809); Add("en-TT", 0x2C09);
        Add("en-ZW", 0x3009); Add("en-PH", 0x3409); Add("en-IN", 0x4009); Add("en-MY", 0x4409); Add("en-SG", 0x4809);
        Add("fr-FR", 0x040C); Add("fr-BE", 0x080C); Add("fr-CA", 0x0C0C); Add("fr-CH", 0x100C); Add("fr-LU", 0x140C);
        Add("fr-MC", 0x180C);
        Add("de-DE", 0x0407); Add("de-CH", 0x0807); Add("de-AT", 0x0C07); Add("de-LU", 0x1007); Add("de-LI", 0x1407);
        Add("es-ES", 0x0C0A); Add("es-MX", 0x080A); Add("es-GT", 0x100A); Add("es-CR", 0x140A); Add("es-PA", 0x180A);
        Add("es-DO", 0x1C0A); Add("es-VE", 0x200A); Add("es-CO", 0x240A); Add("es-PE", 0x280A); Add("es-AR", 0x2C0A);
        Add("es-EC", 0x300A); Add("es-CL", 0x340A); Add("es-UY", 0x380A); Add("es-PY", 0x3C0A); Add("es-BO", 0x400A);
        Add("es-SV", 0x440A); Add("es-HN", 0x480A); Add("es-NI", 0x4C0A); Add("es-PR", 0x500A); Add("es-US", 0x540A);
        // Languages without a country: the language alone.
        foreach (var key in table.Keys.ToList())
        {
            var language = key[..key.IndexOf('-')];
            table.TryAdd(language, table[key] & 0x3FF);
        }
        return table;
    }
}
