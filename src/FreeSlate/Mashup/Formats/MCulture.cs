using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>
/// How a region writes numbers and dates. The data is the engine's own (measured in Excel), not that of the system it
/// runs on: the same formula gives the same text everywhere.
/// </summary>
sealed class MCulture
{
    public MCulture(string name, NumberFormatInfo numbers, DateTimeFormatInfo dates, string era)
    {
        (Name, Numbers, Dates, Era) = (name, numbers, dates, era);
    }

    /// <summary>The name of the region: "de-DE"; empty for the one that belongs to none.</summary>
    public string Name { get; }

    public NumberFormatInfo Numbers { get; }

    public DateTimeFormatInfo Dates { get; }

    /// <summary>What stands for the years since Christ's birth.</summary>
    public string Era { get; }

    /// <summary>What the region writes numbers and dates like that belongs to none: English words, points and signs of the standards.</summary>
    public static MCulture Invariant { get; } = new("", NumberFormatInfo.InvariantInfo, DateTimeFormatInfo.InvariantInfo, "A.D.");

    public static MCulture? Find(string name) => name.Length == 0 ? Invariant : Invariant;

    public int Year(DateTime moment) => moment.Year;

    public int Month(DateTime moment) => moment.Month;

    public int Day(DateTime moment) => moment.Day;

    /// <summary>Whether the letters i and I belong to different letters here, with and without a dot (Turkish).</summary>
    bool HasDotlessI => Name.StartsWith("tr", StringComparison.Ordinal) || Name.StartsWith("az", StringComparison.Ordinal);

    public string Upper(string text) => (HasDotlessI ? text.Replace('i', 'İ') : text).ToUpperInvariant();

    public string Lower(string text) => (HasDotlessI ? text.Replace('I', 'ı').Replace('İ', 'i') : text).ToLowerInvariant();

    public TimeSpan LocalOffset(DateTime moment) => TimeSpan.Zero;
}
