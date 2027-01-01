namespace FreeSlate.Xlsx;

/// <summary>
/// The way a number was typed into a cell, which brings the number format Excel gives the cell with it: separators of
/// thousands, a percent sign, the currency, an exponent, a fraction, a date or a time of some kind. Measured from
/// Excel 16 in German (XlsxCheck entries).
/// </summary>
enum EntryShape : byte
{
    /// <summary>A number that brings no format: "5", "-5,5", "(5)", "00123", a time with sixty minutes.</summary>
    None,
    /// <summary>"1.234": #,##0.</summary>
    Grouped,
    /// <summary>"1.234,5", also "1.000,": #,##0.00.</summary>
    GroupedDecimals,
    /// <summary>"5%": 0%.</summary>
    Percent,
    /// <summary>"5,5%", "5,0%", "1 1/2%": 0.00%.</summary>
    PercentDecimals,
    /// <summary>"1E5": 0.00E+00.</summary>
    Scientific,
    /// <summary>"1 1/2": # ?/?.</summary>
    Fraction,
    /// <summary>"1 1/16", a fraction below ten or more: # ??/??.</summary>
    FractionWide,
    /// <summary>"5 €": the currency without decimals, negative numbers red.</summary>
    Currency,
    /// <summary>"5,5 €", "5, €": the currency with two decimals.</summary>
    CurrencyDecimals,
    /// <summary>"€ 5" read from a file, the euro before the number: [$€-2] #,##0.</summary>
    EuroBefore,
    /// <summary>"€ 5,50" read from a file: [$€-2] #,##0.00.</summary>
    EuroBeforeDecimals,
    /// <summary>"5 €" read from a file where the euro is not the culture's currency: #,##0 [$€-1].</summary>
    EuroAfter,
    /// <summary>"5.50 €" read from a file where the euro is not the culture's currency: #,##0.00 [$€-1].</summary>
    EuroAfterDecimals,
    /// <summary>"1.5.2026", "2026-05-01": the short date.</summary>
    Date,
    /// <summary>"1. Mai 2026": d-mmm-yy.</summary>
    DayMonthYear,
    /// <summary>"1.5", "1. Mai", "1/2": d-mmm.</summary>
    DayMonth,
    /// <summary>"Mai 2026", "5.26", "12/13": mmm-yy.</summary>
    MonthYear,
    /// <summary>"1.5.2026 12:30": the short date with hours and minutes.</summary>
    DateTime,
    /// <summary>"12:30": h:mm.</summary>
    Time,
    /// <summary>"12:30:45": h:mm:ss.</summary>
    TimeSeconds,
    /// <summary>"12:30 PM": h:mm AM/PM.</summary>
    TimeHalf,
    /// <summary>"12:30:45 PM": h:mm:ss AM/PM.</summary>
    TimeHalfSeconds,
    /// <summary>"25:00", more than a day's hours: [h]:mm:ss.</summary>
    Hours,
    /// <summary>"12:30:45,5", seconds with a fraction: mm:ss.0.</summary>
    Tenths,
    /// <summary>With the signs of East Asia: "2026年1月2日".</summary>
    SignedDate,
    /// <summary>"2026年1月".</summary>
    SignedMonth,
    /// <summary>"1月2日".</summary>
    SignedDay,
    /// <summary>"10時30分".</summary>
    SignedTime,
    /// <summary>"10時30分15秒".</summary>
    SignedTimeSeconds,
    /// <summary>"上午10时30分".</summary>
    SignedHalf,
    /// <summary>"上午10时30分15秒".</summary>
    SignedHalfSeconds,
    /// <summary>"R8.1.2", a year of a Japanese era.</summary>
    EraDate,
    /// <summary>"令和8年1月2日", "民國115年1月2日".</summary>
    EraSigned,
}

// What a text typed into a cell is: a number with the format its notation brings, a logical value, an error value or
// text, as Excel takes it when the entry is confirmed (measured from Excel 16 in German).
public sealed partial class Culture
{
    /// <summary>
    /// Reads a text typed into a cell. The culture's logical values and the error values of old (#DIV/0!, #NV) count
    /// in any case of letters, nothing around them; the errors Excel got later (#ÜBERLAUF!, #CALC!) are texts there.
    /// A number may have blanks around it, a date or a time only after it. A fraction alone ("1/2") is a date in
    /// cells of the general format or one of dates and times, a fraction in others. What reads as nothing else is
    /// the text as typed. The shape tells the format the notation brings; an exponent beyond what Excel keeps brings
    /// the scientific format to the text it stays. Digits of other scripts are read as what they are; the format Excel
    /// gives a cell then to show them so again ([$-2000401]0 for "\u0665") is not brought here.
    /// </summary>
    /// <param name="file">
    /// Whether the text is read from a text file, as Excel opens a CSV file: the currency counts only where the culture
    /// writes it, and it and the euro bring formats of their own (measured).
    /// </param>
    internal CellValue ReadEntry(string text, bool date1904, int year, bool slashIsDate, out EntryShape shape, bool file = false)
    {
        shape = EntryShape.None;
        if (IsTrue(text))
            return CellValue.From(true);
        if (IsFalse(text))
            return CellValue.From(false);
        if (text.StartsWith('#'))
        {
            foreach (var error in Typable)
            {
                if (Language.IsError(text, error))
                    return CellValue.From(error);
            }
            return CellValue.From(text);
        }
        var span = text.AsSpan().Trim(' ');
        // A percentage of money is no number ("5%€", "€5%").
        if (span.Length is 0 or > 255 || span.Contains('%') && (span.Contains(CurrencySymbol, StringComparison.Ordinal) || span.Contains('€')))
            return CellValue.From(text);
        span = OwnDigits(span);
        if (!slashIsDate && TryParseSlash(span, out var number, out shape))
            return CellValue.From(number);
        if (TryParsePlain(span, out number, out shape, file))
            return CellValue.From(number);
        if (shape == EntryShape.Scientific)
            return CellValue.From(text);
        if (TryParseFraction(span, alone: false, out number, out shape))
            return CellValue.From(number);
        // A date or a time begins the text: after a blank it is none.
        if (text[0] != ' ' && TryParseDate(span, date1904, year, out number, out shape))
            return CellValue.From(number);
        shape = EntryShape.None;
        return CellValue.From(text);
    }

    /// <summary>The error values a cell takes typed (measured): the seven of old.</summary>
    static readonly CellError[] Typable =
        [CellError.Null, CellError.DivisionByZero, CellError.Value, CellError.Reference, CellError.Name, CellError.Number, CellError.NotAvailable];

    /// <summary>
    /// The number format a shape of typed number brings, in the notation of files: one of the built-in formats, the
    /// currency's as the culture's Excel writes it. Null for a number that brings none.
    /// </summary>
    internal string? EntryFormat(EntryShape shape, bool file = false)
    {
        // Read from a file, the currency's formats are the built-in ones of the culture's Excel (measured).
        switch (shape)
        {
            case EntryShape.Currency when file:
                return FormatWords.English.BuiltIn[6];
            case EntryShape.CurrencyDecimals when file:
                return FormatWords.English.BuiltIn[8];
            case EntryShape.EuroBefore:
                return "[$€-2]\\ #,##0;[Red]\\-[$€-2]\\ #,##0";
            case EntryShape.EuroBeforeDecimals:
                return "[$€-2]\\ #,##0.00;[Red]\\-[$€-2]\\ #,##0.00";
            case EntryShape.EuroAfter:
                return "#,##0\\ [$€-1];[Red]\\-#,##0\\ [$€-1]";
            case EntryShape.EuroAfterDecimals:
                return "#,##0.00\\ [$€-1];[Red]\\-#,##0.00\\ [$€-1]";
            case >= EntryShape.SignedDate:
                return SignedFormat(shape);
        }
        var id = shape switch
        {
            EntryShape.Grouped => 3, EntryShape.GroupedDecimals => 4, EntryShape.Percent => 9, EntryShape.PercentDecimals => 10,
            EntryShape.Scientific => 11, EntryShape.Fraction => 12, EntryShape.FractionWide => 13, EntryShape.Date => 14,
            EntryShape.DayMonthYear => 15, EntryShape.DayMonth => 16, EntryShape.MonthYear => 17, EntryShape.TimeHalf => 18,
            EntryShape.TimeHalfSeconds => 19, EntryShape.Time => 20, EntryShape.TimeSeconds => 21, EntryShape.DateTime => 22,
            EntryShape.Hours => 46, EntryShape.Tenths => 47,
            EntryShape.Currency => -1, EntryShape.CurrencyDecimals => -2,
            _ => 0,
        };
        return id switch
        {
            0 => null,
            -1 => Words.EntryCurrency,
            -2 => Words.EntryCurrencyDecimals,
            _ => FormatWords.English.BuiltIn[id],
        };
    }
}
