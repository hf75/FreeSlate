using System.Globalization;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>What a value in a pivot cache is: nothing (a blank cell of the source), a number, a text, a logical value, an error or a date.</summary>
public enum PivotValueKind : byte
{
    Missing,
    Number,
    Text,
    Logical,
    Error,
    Date,
}

/// <summary>
/// A value of a pivot cache: an item a field's records share, or a value a record holds itself. A date is a day's
/// number as the workbook counts them (the cache writes it as a date and time of the calendar).
/// </summary>
public readonly struct PivotValue : IEquatable<PivotValue>
{
    readonly double number;
    readonly string? text;

    PivotValue(PivotValueKind kind, double number, string? text)
    {
        Kind = kind;
        this.number = number;
        this.text = text;
    }

    public PivotValueKind Kind { get; }

    /// <summary>A number's value, a date's number.</summary>
    public double Number => number;

    public string Text => text ?? "";

    public bool Logical => number != 0;

    public CellError Error => (CellError)(int)number;

    public bool IsMissing => Kind == PivotValueKind.Missing;

    public static PivotValue Missing => default;

    public static PivotValue FromNumber(double value) => new(PivotValueKind.Number, value, null);

    public static PivotValue FromText(string value) => new(PivotValueKind.Text, 0, value ?? throw new ArgumentNullException(nameof(value)));

    public static PivotValue FromLogical(bool value) => new(PivotValueKind.Logical, value ? 1 : 0, null);

    public static PivotValue FromError(CellError value) => new(PivotValueKind.Error, (int)value, null);

    public static PivotValue FromDate(double serial) => new(PivotValueKind.Date, Math.Round(serial * 86400) / 86400, null);

    /// <summary>The value as a cell holds it: a date as its number, nothing as an empty cell.</summary>
    public CellValue ToCell() => Kind switch
    {
        PivotValueKind.Number or PivotValueKind.Date => number,
        PivotValueKind.Text => text!,
        PivotValueKind.Logical => number != 0,
        PivotValueKind.Error => Error,
        _ => CellValue.Empty,
    };

    /// <summary>
    /// A cell's value as a cache holds it; a number shown as a date becomes a date where the field holds dates. The errors newer
    /// than caches (#FIELD!, #CALC!) are #VALUE! there: Excel shows them in a table but cannot save it, and opens no file whose
    /// cache names one (measured).
    /// </summary>
    public static PivotValue FromCell(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => FromNumber(value.Number),
        ValueKind.Text => FromText(value.Text),
        ValueKind.Logical => FromLogical(value.Logical),
        ValueKind.Error => FromError(value.IsRichError ? CellError.Value : value.Error),
        _ => Missing,
    };

    public bool Equals(PivotValue other) => Kind == other.Kind && number.Equals(other.number) && string.Equals(text, other.text, StringComparison.Ordinal);

    public override bool Equals(object? other) => other is PivotValue value && Equals(value);

    public override int GetHashCode() => HashCode.Combine(Kind, number, text);

    public static bool operator ==(PivotValue left, PivotValue right) => left.Equals(right);

    public static bool operator !=(PivotValue left, PivotValue right) => !left.Equals(right);

    public override string ToString() => Kind switch
    {
        PivotValueKind.Number => number.ToString("R", CultureInfo.InvariantCulture),
        PivotValueKind.Date => DateText(number, false),
        PivotValueKind.Text => text!,
        PivotValueKind.Logical => number != 0 ? "TRUE" : "FALSE",
        PivotValueKind.Error => CellErrors.Text(Error),
        _ => "",
    };

    /// <summary>A day's number as a cache writes it: 2024-03-01T00:00:00.</summary>
    internal static string DateText(double serial, bool date1904)
    {
        var day = Math.Floor(serial);
        // Caches count days as dates of automation do: day 0 is 30 December 1899 (1 January 1904 counted from 1904),
        // so that the days before March 1900, which a sheet counts with a 29 February 1900, are a day earlier.
        var origin = date1904 ? Base1904 : Base1900;
        var date = DateOnly.FromDayNumber((int)Math.Clamp(origin.DayNumber + day, 0, DateOnly.MaxValue.DayNumber));
        var (year, month, dayOfMonth) = (date.Year, date.Month, date.Day);
        var seconds = (long)Math.Round((serial - day) * 86400, MidpointRounding.AwayFromZero);
        if (seconds >= 86400)
            seconds = 86399;
        return string.Create(CultureInfo.InvariantCulture,
            $"{year:0000}-{month:00}-{dayOfMonth:00}T{seconds / 3600:00}:{seconds / 60 % 60:00}:{seconds % 60:00}");
    }

    /// <summary>A date and time as a cache writes it (2024-03-01T00:00:00, a fraction of a second or a zone allowed) as a day's number; null for what is none.</summary>
    internal static double? ParseDate(string text, bool date1904)
    {
        var span = text.AsSpan().Trim();
        if (span.Length < 10 || span[4] != '-' || span[7] != '-')
            return null;
        if (!int.TryParse(span[..4], NumberStyles.None, CultureInfo.InvariantCulture, out var year)
            || !int.TryParse(span[5..7], NumberStyles.None, CultureInfo.InvariantCulture, out var month)
            || !int.TryParse(span[8..10], NumberStyles.None, CultureInfo.InvariantCulture, out var day))
            return null;
        double time = 0;
        if (span.Length > 10)
        {
            if (span[10] != 'T' || span.Length < 19 || span[13] != ':' || span[16] != ':')
                return null;
            if (!int.TryParse(span[11..13], NumberStyles.None, CultureInfo.InvariantCulture, out var hours)
                || !int.TryParse(span[14..16], NumberStyles.None, CultureInfo.InvariantCulture, out var minutes))
                return null;
            var rest = span[17..];
            var end = 0;
            while (end < rest.Length && (char.IsAsciiDigit(rest[end]) || rest[end] == '.'))
                end++;
            if (!double.TryParse(rest[..end], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var seconds))
                return null;
            time = (hours * 3600 + minutes * 60 + seconds) / 86400;
        }
        // Days counted as dates of automation count them (see DateText); 1900-01-00 and 1900-02-29, which no calendar
        // has, as a sheet counts them.
        int? serial = year == 1900 && month == 1 && day == 0 ? 0
            : year == 1900 && month == 2 && day == 29 && !date1904 ? 60
            : year is >= 1 and <= 9999 && month is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(year, month)
                ? new DateOnly(year, month, day).DayNumber - (date1904 ? Base1904 : Base1900).DayNumber
                : null;
        return serial == null ? null : serial.Value + time;
    }

    static readonly DateOnly Base1900 = new(1899, 12, 30);
    static readonly DateOnly Base1904 = new(1904, 1, 1);
}
