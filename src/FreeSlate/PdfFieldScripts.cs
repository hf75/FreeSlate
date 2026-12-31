using System.Globalization;
using System.Text;

namespace FreeSlate;

/// <summary>What programs do with the value of a field, as JavaScript. The scripts that are made here are single calls of
/// the functions that Acrobat has for its own formats. All programs that run scripts in forms know them, and
/// <see cref="PdfFormulas"/> carries them out without any script engine:
/// <c>PdfFieldScripts.Number(2, ".", ",", " €").Sum("net", "tax")</c>.</summary>
public sealed record PdfFieldScripts
{
    /// <summary>Asked whenever something is typed, and once more before it becomes the value.</summary>
    public string Keystroke { get; init; } = "";

    /// <summary>Asked whether a new value is allowed.</summary>
    public string Validate { get; init; } = "";

    /// <summary>Makes the value from those of other fields, whenever one of them changes.</summary>
    public string Calculate { get; init; } = "";

    /// <summary>Makes what is shown from the value.</summary>
    public string Format { get; init; } = "";

    internal bool Empty => Keystroke.Length+Validate.Length+Calculate.Length+Format.Length == 0;

    /// <summary>Numbers with a fixed count of decimals.</summary>
    /// <param name="grouping">What stands between the thousands: nothing, a comma or an apostrophe if the decimals begin
    /// with a point, nothing or a point if they begin with a comma.</param>
    /// <param name="point">What the decimals begin with, a point or a comma.</param>
    /// <param name="currency">What stands behind the number, or before it, with a blank if there is to be one.</param>
    /// <param name="red">Whether numbers below zero are red.</param>
    /// <param name="brackets">Whether they stand in brackets instead of behind a minus.</param>
    public static PdfFieldScripts Number(int decimals = 2,string grouping = "",string point = ".",string currency = "",bool currencyFirst = false,
        bool red = false,bool brackets = false)
    {
        ArgumentNullException.ThrowIfNull(currency);
        string rest = Call(Places(decimals),Separators(grouping,point),(red ? 1 : 0)+(brackets ? 2 : 0),0,currency,currencyFirst);
        return new() { Keystroke = "AFNumber_Keystroke"+rest,Format = "AFNumber_Format"+rest };
    }

    /// <summary>Shares of one, shown in percent: 0.25 is 25%.</summary>
    /// <inheritdoc cref="Number"/>
    public static PdfFieldScripts Percent(int decimals = 0,string grouping = "",string point = ".")
    {
        string rest = Call(Places(decimals),Separators(grouping,point));
        return new() { Keystroke = "AFPercent_Keystroke"+rest,Format = "AFPercent_Format"+rest };
    }

    /// <summary>Dates and times.</summary>
    /// <param name="pattern">How they are written: d, dd, ddd and dddd for the day, m to mmmm for the month, yy or yyyy
    /// for the year, H or HH and h or hh for the hour of 24 or 12, MM for the minutes, ss for the seconds, tt for am and
    /// pm: <c>dd.mm.yyyy</c>.</param>
    public static PdfFieldScripts Date(string pattern)
    {
        if (string.IsNullOrWhiteSpace(pattern) || pattern.Length > 80 || pattern.Any(c => !("dmyHhMst/.,:- ").Contains(c)))
            throw new ArgumentException("Expected a pattern for dates such as dd.mm.yyyy.",nameof(pattern));
        return new() { Keystroke = "AFDate_KeystrokeEx"+Call(pattern),Format = "AFDate_FormatEx"+Call(pattern) };
    }

    /// <summary>The same, but only numbers between two limits are allowed. Without one of them there is no limit on this
    /// side.</summary>
    public PdfFieldScripts Between(decimal? least,decimal? greatest) =>
        this with { Validate = "AFRange_Validate"+Call(least != null,least ?? 0,greatest != null,greatest ?? 0) };

    /// <summary>The same, but the value is the sum of other fields.</summary>
    /// <param name="fields">Their full names.</param>
    public PdfFieldScripts Sum(params IReadOnlyList<string> fields) => Simple("SUM",fields);

    /// <summary>The same, but the value is the product of other fields.</summary>
    /// <inheritdoc cref="Sum"/>
    public PdfFieldScripts Product(params IReadOnlyList<string> fields) => Simple("PRD",fields);

    /// <summary>The same, but the value is the average of other fields.</summary>
    /// <inheritdoc cref="Sum"/>
    public PdfFieldScripts Average(params IReadOnlyList<string> fields) => Simple("AVG",fields);

    /// <summary>The same, but the value is the least one of other fields.</summary>
    /// <inheritdoc cref="Sum"/>
    public PdfFieldScripts Least(params IReadOnlyList<string> fields) => Simple("MIN",fields);

    /// <summary>The same, but the value is the greatest one of other fields.</summary>
    /// <inheritdoc cref="Sum"/>
    public PdfFieldScripts Greatest(params IReadOnlyList<string> fields) => Simple("MAX",fields);

    PdfFieldScripts Simple(string function,IReadOnlyList<string> fields)
    {
        ArgumentNullException.ThrowIfNull(fields);
        if (fields.Count is 0 or > 4096 || fields.Any(string.IsNullOrEmpty)) throw new ArgumentException("Expected the names of the fields to calculate with.",nameof(fields));
        return this with { Calculate = "AFSimple_Calculate"+Call(function,fields) };
    }

    static int Places(int decimals) => decimals is >= 0 and <= 20 ? decimals : throw new ArgumentOutOfRangeException(nameof(decimals));

    static int Separators(string grouping,string point) => (grouping,point) switch
    {
        (",",".") => 0, ("" or null,".") => 1, (".",",") => 2, ("" or null,",") => 3, ("'" or "\u2019",".") => 4,
        _ => throw new ArgumentException("There is no such number format for forms.",nameof(grouping))
    };

    static string Call(params ReadOnlySpan<object> arguments)
    {
        var call = new StringBuilder("(");
        foreach (var argument in arguments)
        {
            if (call.Length > 1) call.Append(", ");
            switch (argument)
            {
                case string text: Quote(call,text); break;
                case bool truth: call.Append(truth ? "true" : "false"); break;
                case IReadOnlyList<string> names:
                    call.Append("new Array(");
                    for (int i = 0; i < names.Count; i++) Quote(i == 0 ? call : call.Append(", "),names[i]);
                    call.Append(')');
                    break;
                default: call.Append(Convert.ToString(argument,CultureInfo.InvariantCulture)); break;
            }
        }
        return call.Append(");").ToString();
    }

    internal static void Quote(StringBuilder call,string text)
    {
        call.Append('"');
        foreach (char c in text)
            _ = c switch
            {
                '"' or '\\' => call.Append('\\').Append(c),
                < ' ' or '\u2028' or '\u2029' => call.Append(CultureInfo.InvariantCulture,$"\\u{(int)c:X4}"),
                _ => call.Append(c)
            };
        call.Append('"');
    }
}
