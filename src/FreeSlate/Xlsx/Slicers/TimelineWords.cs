using System.Globalization;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// What Excel writes on timelines: the names of the levels, of the tiles and of periods, in German as measured, in all
/// other languages in English, whose words are not measured (the months are the culture's).
/// </summary>
sealed class TimelineWords
{
    readonly bool german;
    readonly Culture culture;

    TimelineWords(Culture culture) => (this.culture, german) = (culture, culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase));

    public static TimelineWords For(Culture culture) => new(culture);

    /// <summary>The name of the period where nothing is filtered.</summary>
    public string All => german ? "Alle Zeiträume" : "All Periods";

    /// <summary>The names of the levels, in the order of <see cref="TimelineLevel"/>.</summary>
    public string[] Levels => german ? ["JAHRE", "QUARTALE", "MONATE", "TAGE"] : ["YEARS", "QUARTERS", "MONTHS", "DAYS"];

    static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);

    static string Quarter(DateTime day) => "Q" + Number((day.Month - 1) / 3 + 1);

    string Month(DateTime day) => culture.ShortMonths[day.Month - 1];

    /// <summary>The labels of a tile: that of what it belongs to, which is written above the first one of it, and its own.</summary>
    public (string Above, string Own) Tile(DateTime start, TimelineLevel level) => level switch
    {
        TimelineLevel.Years => ("", Number(start.Year)),
        TimelineLevel.Quarters => (Number(start.Year), Quarter(start)),
        TimelineLevel.Months => (Number(start.Year), Month(start).ToUpperInvariant()),
        _ => ($"{Month(start).ToUpperInvariant()} {Number(start.Year)}", Number(start.Day)),
    };

    /// <summary>The labels of a level's tiles by which their width goes.</summary>
    public IEnumerable<string> Sample(TimelineLevel level) => level switch
    {
        TimelineLevel.Years => ["0000"],
        TimelineLevel.Quarters => Enumerable.Range(0, 4).Select(q => Quarter(new DateTime(2000, 1 + 3 * q, 1))),
        TimelineLevel.Months => culture.ShortMonths.Take(12),
        _ => ["00"],
    };

    string Day(DateTime day) => $"{Number(day.Day)} {Month(day)}";

    /// <summary>
    /// The name of a filter that is no period: "Vor dem oder am 1 Mai 2024", "Nicht zwischen 1 Mai 2024 - 31 Jul 2024",
    /// "Alle Datumsangaben in Q1"; null where files call the filter otherwise or its days are missing.
    /// </summary>
    public string? Other(string type, IReadOnlyList<DateTime> days)
    {
        string Full(int index) => $"{Day(days[index])} {Number(days[index].Year)}";
        var all = german ? "Alle Datumsangaben in " : "All Dates in ";
        return (type, days.Count) switch
        {
            ("dateNotEqual", > 0) => (german ? "Nicht " : "Not ") + Full(0),
            ("dateOlderThan", > 0) => (german ? "Vor dem " : "Before ") + Full(0),
            ("dateOlderThanOrEqual", > 0) => (german ? "Vor dem oder am " : "Before or On ") + Full(0),
            ("dateNewerThan", > 0) => (german ? "Nach dem " : "After ") + Full(0),
            ("dateNewerThanOrEqual", > 0) => (german ? "Nach dem oder am " : "After or On ") + Full(0),
            ("dateNotBetween", > 1) => $"{(german ? "Nicht zwischen " : "Not Between ")}{Full(0)} - {Full(1)}",
            (['Q', >= '1' and <= '4'], _) => all + type,
            (['M', .. var month], _) when int.TryParse(month, NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number is >= 1 and <= 12 => all + culture.Months[number - 1],
            _ => null,
        };
    }

    /// <summary>
    /// The name of a period, of whole years, quarters or months where it consists of them: "2023 - 2024", "Q4 2023 - Q1 2024",
    /// "Feb - Apr 2024", "5 - 9 Mrz 2024", but of nothing larger than the level the period was chosen in. Between days of
    /// two months Excel leaves two blanks before the year.
    /// </summary>
    public string Period(DateTime first, DateTime last, TimelineLevel level)
    {
        var (year, whole) = (Number(last.Year), first.Day == 1 && last.Day == DateTime.DaysInMonth(last.Year, last.Month));
        if (whole && level == TimelineLevel.Years && first.Month == 1 && last.Month == 12)
            return first.Year == last.Year ? year : $"{Number(first.Year)} - {year}";
        if (whole && level <= TimelineLevel.Months)
        {
            Func<DateTime, string> name = level <= TimelineLevel.Quarters && first.Month % 3 == 1 && last.Month % 3 == 0 ? Quarter : Month;
            var (from, to) = (name(first), name(last));
            return first.Year != last.Year ? $"{from} {Number(first.Year)} - {to} {year}" : from != to ? $"{from} - {to} {year}" : $"{to} {year}";
        }
        return first.Year != last.Year ? $"{Day(first)} {Number(first.Year)} - {Day(last)} {year}"
            : first.Month != last.Month ? $"{Day(first)} - {Day(last)}  {year}"
            : first.Day != last.Day ? $"{Number(first.Day)} - {Day(last)} {year}"
            : $"{Day(last)} {year}";
    }
}
