using System.Globalization;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// A table from outside as the cells of a sheet hold it (measured with queries over #table, XlsxCheck make 46): columns no cell
/// can show are left out; an empty text is a text, null no value; an error leaves its cell empty and is counted by its row; what
/// is no finite number is #NUM!; dates are the numbers of the calendar from 1900, also in a workbook that counts from 1904.
/// </summary>
sealed class SourceCells
{
    /// <summary>The most characters a cell holds: what is longer is cut.</summary>
    const int MostText = 32767;

    static readonly DateTime First = new(1899, 12, 30);

    SourceCells(List<SourceColumn> columns, List<CellValue[]> rows, int errors, bool cut) => (Columns, Rows, Errors, Cut) = (columns, rows, errors, cut);

    public IReadOnlyList<SourceColumn> Columns { get; }

    /// <summary>The rows, each with a value for every column.</summary>
    public IReadOnlyList<CellValue[]> Rows { get; }

    /// <summary>How many rows have an error in place of a value.</summary>
    public int Errors { get; }

    /// <summary>Whether the source has more rows than were asked for.</summary>
    public bool Cut { get; }

    /// <summary>Goes through the rows of a source, as many as have a place.</summary>
    /// <exception cref="InvalidOperationException">The source has no column a cell can show.</exception>
    public static SourceCells Of(SourceTable table, int most, CancellationToken cancel = default)
    {
        var (columns, places) = (new List<SourceColumn>(), new List<int>());
        for (var i = 0; i < table.Columns.Count; i++)
        {
            if (table.Columns[i].Type == SourceType.Hidden)
                continue;
            columns.Add(table.Columns[i]);
            places.Add(i);
        }
        if (columns.Count == 0)
            throw new InvalidOperationException("The source returned no columns that a sheet can show.");
        var rows = new List<CellValue[]>();
        var errors = 0;
        foreach (var row in table.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            if (rows.Count >= most)
                return new SourceCells(columns, rows, errors, true);
            var (cells, bad) = (new CellValue[columns.Count], false);
            for (var i = 0; i < cells.Length; i++)
            {
                var value = places[i] < row.Length ? row[places[i]] : null;
                bad |= value is SourceError;
                cells[i] = Of(value);
            }
            if (bad)
                errors++;
            rows.Add(cells);
        }
        return new SourceCells(columns, rows, errors, false);
    }

    /// <summary>The first rows, as many as have a place on the sheet.</summary>
    public SourceCells Leading(int most) => Rows.Count <= most ? this : new SourceCells([.. Columns], [.. Rows.Take(Math.Max(most, 0))], Errors, true);

    /// <summary>What a cell holds of a value from outside.</summary>
    internal static CellValue Of(object? value) => value switch
    {
        null or DBNull or SourceError => CellValue.Empty,
        string text => CellValue.From(text.Length > MostText ? text[..MostText] : text),
        double number => double.IsFinite(number) ? CellValue.From(number) : CellValue.From(CellError.Number),
        float number => float.IsFinite(number) ? CellValue.From((double)number) : CellValue.From(CellError.Number),
        bool logical => CellValue.From(logical),
        DateTime moment => CellValue.From(Serial(moment)),
        DateOnly day => CellValue.From(Serial(day.ToDateTime(TimeOnly.MinValue))),
        // A date with a zone shows the time its own clock shows.
        DateTimeOffset moment => CellValue.From(Serial(moment.DateTime)),
        TimeOnly time => CellValue.From(time.Ticks / (double)TimeSpan.TicksPerDay),
        TimeSpan span => CellValue.From(span.Ticks / (double)TimeSpan.TicksPerDay),
        CellValue cell => cell,
        byte or sbyte or short or ushort or int or uint or long or ulong or decimal => CellValue.From(Convert.ToDouble(value, CultureInfo.InvariantCulture)),
        IFormattable other => CellValue.From(other.ToString(null, CultureInfo.InvariantCulture)),
        _ => CellValue.From(value.ToString() ?? ""),
    };

    /// <summary>
    /// The number of a moment: days since the 30th of December 1899. Excel's calendar has a day of February 1900 too many, so
    /// the days from the 31st of December 1899 to it are one less (measured: the 1st of January 1900 is 1); those before are
    /// counted on below zero.
    /// </summary>
    internal static double Serial(DateTime moment)
    {
        var days = (moment - First).Ticks / (double)TimeSpan.TicksPerDay;
        return days >= 1 && moment < new DateTime(1900, 3, 1) ? days - 1 : days;
    }

    /// <summary>
    /// The number format the cells of a type are given (measured); null for a type whose cells keep the one they have: the short
    /// date, the short date with the time, Excel's own long time, and days, hours, minutes and seconds with the sign the
    /// workbook's language writes dates with between days and hours.
    /// </summary>
    internal static string? Format(SourceType type, Culture culture) => type switch
    {
        SourceType.Text => "General",
        SourceType.Date => "m/d/yyyy",
        SourceType.DateTime or SourceType.DateTimeZone => "m/d/yyyy h:mm",
        SourceType.Time => "[$-F400]h:mm:ss AM/PM",
        SourceType.Duration => culture.Words.DateSeparator == "." ? "d/hh:mm:ss" : "d.hh:mm:ss",
        _ => null,
    };
}
