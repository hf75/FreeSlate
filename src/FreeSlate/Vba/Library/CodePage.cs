namespace FreeSlate.Vba.Library;

/// <summary>
/// The characters of Windows' code page 1252, which "bytes" means to a program on a machine of Western Europe: Asc, StrConv and the statements for files turn texts into
/// them. A character the page does not have becomes one that resembles it ("Ā" is "A", "∞" is "8") or "?".
/// </summary>
static class CodePage
{
    /// <summary>The first of each stands in for the others (measured with Asc for all 65,536 characters; those of 359 that are not wide letters).</summary>
    static readonly string[] Alike =
    [
        " \u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2008\u2009\u200A\u3000", "!ǃ", "\"\u02BA\u030E\u201F″‶", "%٪", "'\u02B9\u02BC\u02C8\u201B′", "(⌠", ")⌡", "*∗",
        "+┌┐└┘├┼╒╓╔╕╖╗╘╙╚╛╜╝╪╫╬", "-\u2010\u2011\u2012\u2015−─┬┴═╤╥╦╧╨╩", "/⁄∕", "0₀", "1₁", "2₂", "3₃", "4⁴₄", "5⁵₅", "6⁶₆", "7⁷₇", "8⁸₈∞", "9₉", ":։∶", ";;", "<\u2329\u3008", "=‗≡≤≥",
        ">\u232A\u3009", "AĀĂĄǍǞ", "Bℬ", "CĆĈĊČℂℭ", "DĎ", "EĒĔĖĘĚℇℰ", "FΦℱ", "GĜĞĠĢǤǦΓ", "HĤĦℋℌℍ", "IĨĪĬĮİƗǏℐℑ", "JĴ", "KĶǨK", "LĹĻĽŁℒ", "Mℳ", "NŃŅŇℕ", "OŌŎŐƟƠǑǪǬΩ", "P₧℘ℙ", "Qℚ",
        "RŔŖŘℛℜℝ", "SŚŜŞΣ", "TŢŤŦƮΘ", "UŨŪŬŮŰŲƯǓǕǗǙǛ", "WŴ", "YŶ", "ZŹŻℤℨ", "[\u301A", "\\∖", "]\u301B", "^\u02C4\u0302⌃", "_\u02CD\u0331\u0332▄", "`\u02CB\u0300‵", "aāăąǎǟα", "bƀ",
        "cćĉċč", "dďđδ", "eēĕėęěε℮ℯ", "fφ", "gĝğġģǥǧɡℊ", "hĥħһℎ", "iĩīĭįıǐ", "jĵǰ", "kķǩ", "lĺļľłƚℓ", "nńņň\u207F∩", "oōŏőơǒǫǭℴ", "pπ", "rŕŗř", "sśŝşσ", "tţťŧƫτ", "uũūŭůűųưǔǖǘǚǜ", "v√",
        "wŵ", "yŷ", "zźżƶ", "|ǀ∣❘", "~\u0303∼", "ƒƑ", "˜≈", "\u00A0\u2007\u202F", "¢₡", "£₤", "¤☼", "¦⌂│┤║╞╟╠╡╢╣█▌▐░▒▓■", "¨\u0308", "«≪\u300A", "¬⌐", "¯\u02C9\u0304\u0305▀",
        "°\u02DA\u030A⁰∘", "±∓", "´\u02CA\u0301", "µμ", "·․∙⋅\u30FB", "¸\u0327", "»≫\u300B", "ÅÅ", "ÐĐƉ", "Ø∅", "ßβ",
    ];

    /// <summary>What the bytes from 0x80 to 0x9F are; five of them are no character and stay what they are.</summary>
    const string High = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

    static readonly Dictionary<char, byte> Codes = Build();

    static Dictionary<char, byte> Build()
    {
        var codes = new Dictionary<char, byte>();
        for (var i = 0; i < High.Length; i++)
            codes[High[i]] = (byte)(0x80 + i);
        foreach (var group in Alike)
        {
            var code = group[0] < 0x100 ? (byte)group[0] : codes[group[0]];
            for (var i = 1; i < group.Length; i++)
                codes[group[i]] = code;
        }
        // The wide forms of the letters and signs are these.
        for (var c = '\uFF01'; c <= '\uFF5E'; c++)
            codes[c] = (byte)(c - 0xFEE0);
        return codes;
    }

    public static char Character(byte code) => code is >= 0x80 and < 0xA0 ? High[code - 0x80] : (char)code;

    /// <summary>The byte of a character: what is neither in the page nor like one of it is "?".</summary>
    public static byte Code(char c) => c < 0x80 || c is >= '\xA0' and <= '\xFF' ? (byte)c : Codes.TryGetValue(c, out var code) ? code : (byte)'?';
}
