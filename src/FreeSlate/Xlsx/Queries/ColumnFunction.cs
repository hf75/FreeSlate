using System.Globalization;
using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What the query editor does with each value of a column: the commands for texts, numbers, dates, times and lengths of time.
/// <see cref="QueryEditor.Transform"/> puts the result in the place of the value ("Transform"),
/// <see cref="QueryEditor.AddColumn(ColumnFunction, string, string?)"/> into a new column ("Add Column").
/// </summary>
public sealed class ColumnFunction
{
    ColumnFunction() { }

    /// <summary>The names of the step in the place of the column, of the step with a new column, and of that column, each in English and German.</summary>
    internal (string English, string German) Done { get; private init; }

    internal (string English, string German) Added { get; private init; }

    internal (string English, string German) Column { get; private init; }

    /// <summary>The function, where it takes the value alone: Text.Upper.</summary>
    internal string? Function { get; private init; }

    /// <summary>The expression made of a value.</summary>
    internal Func<string, string> Of { get; private init; } = v => v;

    /// <summary>The type of what it gives; null for none.</summary>
    internal string? Type { get; private init; }

    /// <summary>Whether it takes texts, so that other values are written as texts first.</summary>
    internal bool TakesTexts { get; private init; }

    /// <summary>What it is for values of a type, where that is something else.</summary>
    Func<SourceType, ColumnFunction?>? variant;

    /// <summary>The function for the values of a column.</summary>
    internal ColumnFunction For(SourceType type) => variant?.Invoke(type) ?? this;

    /// <summary>The same with another type, or another expression.</summary>
    ColumnFunction But(string type, Func<string, string>? of = null) => new() { Function = of == null ? Function : null, Of = of ?? Of, Type = type, TakesTexts = TakesTexts, Done = Done, Added = Added, Column = Column };

    /// <summary>What gives a day of a day gives a moment of a moment.</summary>
    ColumnFunction OfItsType()
    {
        variant = type => type switch { SourceType.DateTime => But("type datetime"), SourceType.DateTimeZone => But("type datetimezone"), _ => null };
        return this;
    }

    const string Whole = "Int64.Type", Text = "type text", Decimal = "type number", Day = "type date", Clock = "type time";

    static ColumnFunction Named(string function, string? type, bool isText, (string, string) done, (string, string) added, (string, string) column) =>
        new() { Function = function, Of = value => $"{function}({value})", Type = type, TakesTexts = isText, Done = done, Added = added, Column = column };

    static ColumnFunction With(Func<string, string> of, string? type, bool isText, (string, string) done, (string, string) added, (string, string) column) =>
        new() { Of = of, Type = type, TakesTexts = isText, Done = done, Added = added, Column = column };

    static string Said(int number)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(number);
        return number.ToString(CultureInfo.InvariantCulture);
    }

    static string Quoted(string text)
    {
        ArgumentException.ThrowIfNullOrEmpty(text);
        return MWriter.TextText(text);
    }

    // --- Texts ---------------------------------------------------------------------------------------------------------------

    /// <summary>"lowercase".</summary>
    public static ColumnFunction Lowercase { get; } = Named("Text.Lower", Text, true, ("Lowercased Text", "Kleingeschriebener Text"), ("Inserted Lowercased Text", "Kleingeschriebener Text eingefügt"), ("lowercase", "Kleinbuchstaben"));

    /// <summary>"UPPERCASE".</summary>
    public static ColumnFunction Uppercase { get; } = Named("Text.Upper", Text, true, ("Uppercased Text", "Großgeschriebener Text"), ("Inserted Uppercased Text", "Großgeschriebener Text eingefügt"), ("UPPERCASE", "GROSSBUCHSTABEN"));

    /// <summary>"Capitalize Each Word".</summary>
    public static ColumnFunction CapitalizeWords { get; } = Named("Text.Proper", Text, true, ("Capitalized Each Word", "Ersten Buchstaben im Wort großgeschrieben"), ("Inserted Capitalize Each Word", "Ersten Buchstaben im Wort großgeschrieben eingefügt"), ("Capitalize Each Word", "Ersten Buchstaben im Wort groß schreiben"));

    /// <summary>Without blanks at its ends.</summary>
    public static ColumnFunction Trim { get; } = Named("Text.Trim", Text, true, ("Trimmed Text", "Gekürzter Text"), ("Inserted Trimmed Text", "Gekürzter Text eingefügt"), ("Trim", "Kürzen"));

    /// <summary>Without characters that cannot be printed.</summary>
    public static ColumnFunction Clean { get; } = Named("Text.Clean", Text, true, ("Cleaned Text", "Bereinigter Text"), ("Inserted Cleaned Text", "Bereinigter Text eingefügt"), ("Clean", "Bereinigen"));

    /// <summary>With another text before it.</summary>
    public static ColumnFunction Prefix(string text)
    {
        var said = Quoted(text);
        return With(value => $"{said} & {value}", Text, true, ("Added Prefix", "Hinzugefügtes Präfix"), ("Inserted Prefix", "Präfix eingefügt"), ("Prefix", "Präfix"));
    }

    /// <summary>With another text behind it.</summary>
    public static ColumnFunction Suffix(string text)
    {
        var said = Quoted(text);
        return With(value => $"{value} & {said}", Text, true, ("Added Suffix", "Hinzugefügtes Suffix"), ("Inserted Suffix", "Suffix eingefügt"), ("Suffix", "Suffix"));
    }

    /// <summary>How many characters it has ("Extract", "Length").</summary>
    public static ColumnFunction Length { get; } = Named("Text.Length", Whole, true, ("Calculated Text Length", "Berechnete Textlänge"), ("Inserted Text Length", "Textlänge eingefügt"), ("Length", "Länge"));

    /// <summary>Its first characters.</summary>
    public static ColumnFunction FirstCharacters(int count)
    {
        var said = Said(count);
        return With(value => $"Text.Start({value}, {said})", Text, true, ("Extracted First Characters", "Extrahierte erste Zeichen"), ("Inserted First Characters", "Erste Zeichen eingefügt"), ("First Characters", "Erste Zeichen"));
    }

    /// <summary>Its last characters.</summary>
    public static ColumnFunction LastCharacters(int count)
    {
        var said = Said(count);
        return With(value => $"Text.End({value}, {said})", Text, true, ("Extracted Last Characters", "Extrahierte letzte Zeichen"), ("Inserted Last Characters", "Letzte Zeichen eingefügt"), ("Last Characters", "Letzte Zeichen"));
    }

    /// <summary>Some characters from a place on ("Range").</summary>
    /// <param name="start">The first, from 0.</param>
    /// <param name="count">How many.</param>
    public static ColumnFunction TextRange(int start, int count)
    {
        var said = $"{Said(start)}, {Said(count)}";
        return With(value => $"Text.Middle({value}, {said})", Text, true, ("Extracted Text Range", "Extrahierter Textbereich"), ("Inserted Text Range", "Textbereich eingefügt"), ("Text Range", "Textbereich"));
    }

    /// <summary>What stands before a delimiter.</summary>
    /// <param name="delimiter">The delimiter.</param>
    /// <param name="skip">How many of them are gone past.</param>
    /// <param name="fromEnd">Whether they are counted from the end.</param>
    public static ColumnFunction TextBefore(string delimiter, int skip = 0, bool fromEnd = false)
    {
        var said = Quoted(delimiter) + Place(skip, fromEnd);
        return With(value => $"Text.BeforeDelimiter({value}, {said})", Text, true, ("Extracted Text Before Delimiter", "Extrahierter Text vor Trennzeichen"), ("Inserted Text Before Delimiter", "Text vor Trennzeichen eingefügt"), ("Text Before Delimiter", "Text vor Trennzeichen"));
    }

    /// <summary>What stands behind a delimiter.</summary>
    public static ColumnFunction TextAfter(string delimiter, int skip = 0, bool fromEnd = false)
    {
        var said = Quoted(delimiter) + Place(skip, fromEnd);
        return With(value => $"Text.AfterDelimiter({value}, {said})", Text, true, ("Extracted Text After Delimiter", "Extrahierter Text nach Trennzeichen"), ("Inserted Text After Delimiter", "Text nach Trennzeichen eingefügt"), ("Text After Delimiter", "Text nach Trennzeichen"));
    }

    /// <summary>What stands between two delimiters.</summary>
    public static ColumnFunction TextBetween(string start, string end)
    {
        var said = $"{Quoted(start)}, {Quoted(end)}";
        return With(value => $"Text.BetweenDelimiters({value}, {said})", Text, true, ("Extracted Text Between Delimiters", "Extrahierter Text zwischen Trennzeichen"), ("Inserted Text Between Delimiters", "Text zwischen Trennzeichen eingefügt"), ("Text Between Delimiters", "Text zwischen Trennzeichen"));
    }

    static string Place(int skip, bool fromEnd) => fromEnd ? $", {{{Said(skip)}, RelativePosition.FromEnd}}" : skip == 0 ? "" : ", " + Said(skip);

    /// <summary>What a text in JSON says ("Parse", "JSON").</summary>
    public static ColumnFunction ParseJson { get; } = Named("Json.Document", null, false, ("Parsed JSON", "Analysiertes JSON"), ("Inserted Parsed JSON", "Analysiertes JSON eingefügt"), ("JSON", "JSON"));

    /// <summary>What a text in XML says ("Parse", "XML").</summary>
    public static ColumnFunction ParseXml { get; } = Named("Xml.Tables", null, false, ("Parsed XML", "Analysiertes XML"), ("Inserted Parsed XML", "Analysiertes XML eingefügt"), ("XML", "XML"));

    // --- Numbers -------------------------------------------------------------------------------------------------------------

    static ColumnFunction Reckoned(Func<string, string> of, string? type, (string, string) done, (string, string) added, (string, string) column) => With(of, type, false, done, added, column);

    /// <summary>A number more ("Standard", "Add").</summary>
    public static ColumnFunction Add(StepValue number) => Reckoned(value => $"{value} + {number.Text}", Decimal, ("Added to Column", "Zu Spalte addiert"), ("Inserted Addition", "Addition eingefügt"), ("Addition", "Addition"));

    /// <summary>So many times ("Multiply").</summary>
    public static ColumnFunction Multiply(StepValue number) => Reckoned(value => $"{value} * {number.Text}", Decimal, ("Multiplied Column", "Multiplizierte Spalte"), ("Inserted Multiplication", "Multiplikation eingefügt"), ("Multiplication", "Multiplikation"));

    /// <summary>A number less ("Subtract").</summary>
    public static ColumnFunction Subtract(StepValue number) => Reckoned(value => $"{value} - {number.Text}", Decimal, ("Subtracted from Column", "Von Spalte subtrahiert"), ("Inserted Subtraction", "Subtraktion eingefügt"), ("Subtraction", "Subtraktion"));

    /// <summary>Divided by a number ("Divide").</summary>
    public static ColumnFunction Divide(StepValue number) => Reckoned(value => $"{value} / {number.Text}", Decimal, ("Divided Column", "Dividierte Spalte"), ("Inserted Division", "Division eingefügt"), ("Division", "Division"));

    /// <summary>How often a number goes into it ("Integer-Divide").</summary>
    public static ColumnFunction IntegerDivide(StepValue number) => Reckoned(value => $"Number.IntegerDivide({value}, {number.Text})", Whole, ("Integer-Divided Column", "Ganzzahlig dividierte Spalte"), ("Inserted Integer-Division", "Ganzzahldivision eingefügt"), ("Integer-Division", "Ganzzahldivision"));

    /// <summary>What is left of it then ("Modulo").</summary>
    public static ColumnFunction Modulo(StepValue number) => Reckoned(value => $"Number.Mod({value}, {number.Text})", Decimal, ("Calculated Modulo", "Berechneter Modulo"), ("Inserted Modulo", "Modulo eingefügt"), ("Modulo", "Modulo"));

    /// <summary>So many percent of it ("Percentage").</summary>
    public static ColumnFunction Percentage(StepValue number) => Reckoned(value => $"{value} * {number.Text} / 100", Decimal, ("Calculated Percentage", "Berechneter Prozentsatz"), ("Inserted Percentage", "Prozentsatz eingefügt"), ("Percentage", "Prozentsatz"));

    /// <summary>How many percent of a number it is ("Percent Of").</summary>
    public static ColumnFunction PercentOf(StepValue number) => Reckoned(value => $"{value} / {number.Text} * 100", Decimal, ("Calculated Percent Of", "Berechneter Prozentsatz von"), ("Inserted Percent Of", "Prozentsatz von eingefügt"), ("Percent Of", "Prozentsatz von"));

    /// <summary>Without its sign ("Scientific", "Absolute Value").</summary>
    public static ColumnFunction AbsoluteValue { get; } = Named("Number.Abs", Decimal, false, ("Calculated Absolute Value", "Berechneter Absolutwert"), ("Inserted Absolute Value", "Absolutwert eingefügt"), ("Absolute Value", "Absolutwert"));

    /// <summary>Raised to a power ("Power").</summary>
    public static ColumnFunction Power(StepValue exponent) => Reckoned(value => $"Number.Power({value}, {exponent.Text})", Decimal, ("Calculated Power", "Berechnete Potenz"), ("Inserted Power", "Potenz eingefügt"), ("Power", "Potenz"));

    public static ColumnFunction SquareRoot { get; } = Named("Number.Sqrt", Decimal, false, ("Calculated Square Root", "Berechnete Quadratwurzel"), ("Inserted Square Root", "Quadratwurzel eingefügt"), ("Square Root", "Quadratwurzel"));
    public static ColumnFunction Exponent { get; } = Named("Number.Exp", Decimal, false, ("Calculated Exponent", "Berechneter Exponent"), ("Inserted Exponent", "Exponent eingefügt"), ("Exponent", "Exponent"));

    /// <summary>The logarithm by ten.</summary>
    public static ColumnFunction Logarithm { get; } = Named("Number.Log10", Decimal, false, ("Calculated Base-10 Logarithm", "Berechneter Logarithmus zur Basis 10"), ("Inserted Base-10 Logarithm", "Logarithmus zur Basis 10 eingefügt"), ("Base-10 Logarithm", "Logarithmus zur Basis 10"));
    public static ColumnFunction NaturalLogarithm { get; } = Named("Number.Ln", Decimal, false, ("Calculated Natural Logarithm", "Berechneter natürlicher Logarithmus"), ("Inserted Natural Logarithm", "Natürlicher Logarithmus eingefügt"), ("Natural Logarithm", "Natürlicher Logarithmus"));
    public static ColumnFunction Factorial { get; } = Named("Number.Factorial", Decimal, false, ("Calculated Factorial", "Berechnete Fakultät"), ("Inserted Factorial", "Fakultät eingefügt"), ("Factorial", "Fakultät"));

    public static ColumnFunction Sine { get; } = Named("Number.Sin", Decimal, false, ("Calculated Sine", "Berechneter Sinus"), ("Inserted Sine", "Sinus eingefügt"), ("Sine", "Sinus"));
    public static ColumnFunction Cosine { get; } = Named("Number.Cos", Decimal, false, ("Calculated Cosine", "Berechneter Kosinus"), ("Inserted Cosine", "Kosinus eingefügt"), ("Cosine", "Kosinus"));
    public static ColumnFunction Tangent { get; } = Named("Number.Tan", Decimal, false, ("Calculated Tangent", "Berechneter Tangens"), ("Inserted Tangent", "Tangens eingefügt"), ("Tangent", "Tangens"));
    public static ColumnFunction Arcsine { get; } = Named("Number.Asin", Decimal, false, ("Calculated Arcsine", "Berechneter Arkussinus"), ("Inserted Arcsine", "Arkussinus eingefügt"), ("Arcsine", "Arkussinus"));
    public static ColumnFunction Arccosine { get; } = Named("Number.Acos", Decimal, false, ("Calculated Arccosine", "Berechneter Arkuskosinus"), ("Inserted Arccosine", "Arkuskosinus eingefügt"), ("Arccosine", "Arkuskosinus"));
    public static ColumnFunction Arctangent { get; } = Named("Number.Atan", Decimal, false, ("Calculated Arctangent", "Berechneter Arkustangens"), ("Inserted Arctangent", "Arkustangens eingefügt"), ("Arctangent", "Arkustangens"));

    /// <summary>The next whole number above ("Rounding", "Round Up").</summary>
    public static ColumnFunction RoundUp { get; } = Named("Number.RoundUp", Whole, false, ("Rounded Up", "Aufgerundet"), ("Inserted Round Up", "Aufrunden eingefügt"), ("Round Up", "Aufrunden"));

    /// <summary>The next whole number beneath.</summary>
    public static ColumnFunction RoundDown { get; } = Named("Number.RoundDown", Whole, false, ("Rounded Down", "Abgerundet"), ("Inserted Round Down", "Abrunden eingefügt"), ("Round Down", "Abrunden"));

    /// <summary>Rounded to some decimals ("Round…").</summary>
    public static ColumnFunction Round(int decimals)
    {
        var said = decimals.ToString(CultureInfo.InvariantCulture);
        return Reckoned(value => $"Number.Round({value}, {said})", Decimal, ("Rounded Off", "Gerundet"), ("Inserted Rounding", "Runden eingefügt"), ("Round", "Runden"));
    }

    public static ColumnFunction IsEven { get; } = Named("Number.IsEven", "type logical", false, ("Calculated Is Even", "Berechnetes Ist gerade"), ("Inserted Is Even", "Ist gerade eingefügt"), ("Is Even", "Ist gerade"));
    public static ColumnFunction IsOdd { get; } = Named("Number.IsOdd", "type logical", false, ("Calculated Is Odd", "Berechnetes Ist ungerade"), ("Inserted Is Odd", "Ist ungerade eingefügt"), ("Is Odd", "Ist ungerade"));

    /// <summary>1, 0 or -1 by its sign.</summary>
    public static ColumnFunction Sign { get; } = Named("Number.Sign", Whole, false, ("Calculated Sign", "Berechnetes Vorzeichen"), ("Inserted Sign", "Vorzeichen eingefügt"), ("Sign", "Vorzeichen"));

    // --- Dates ------------------------------------------------------------------------------------------------------------------

    static ColumnFunction Dated(string member, string? type, bool isExtracted, string english, string german, (string, string) done) =>
        Named("Date." + member, type, false, done.Item1.Length > 0 ? done : ((isExtracted ? "Extracted " : "Calculated ") + english, (isExtracted ? "Extrahierter " : "Berechneter ") + german), ("Inserted " + english, german + " eingefügt"), (english, german));

    /// <summary>How long ago it was, by the clock when the query is evaluated.</summary>
    public static ColumnFunction Age { get; } = Aged();

    static ColumnFunction Aged()
    {
        var made = With(value => $"Date.From(DateTime.LocalNow()) - {value}", "type duration", false, ("Calculated Age", "Berechnetes Alter"), ("Inserted Age", "Alter eingefügt"), ("Age", "Alter"));
        made.variant = type => type switch
        {
            SourceType.DateTime => made.But("type duration", value => $"DateTime.LocalNow() - {value}"),
            SourceType.DateTimeZone => made.But("type duration", value => $"DateTimeZone.LocalNow() - {value}"),
            _ => null,
        };
        return made;
    }

    /// <summary>The day of a date with a time ("Date Only").</summary>
    public static ColumnFunction DateOnly { get; } = Named("DateTime.Date", Day, false, ("Extracted Date", "Extrahiertes Datum"), ("Inserted Date", "Datum eingefügt"), ("Date", "Datum"));

    /// <summary>The day a text tells ("Parse").</summary>
    public static ColumnFunction ParseDate { get; } = With(value => $"Date.From(DateTimeZone.From({value}))", Day, false, ("Parsed Date", "Analysiertes Datum"), ("Inserted Parsed Date", "Analysiertes Datum eingefügt"), ("Parse", "Analysieren"));

    public static ColumnFunction Year { get; } = Dated("Year", Whole, true, "Year", "Jahr", ("Extracted Year", "Extrahiertes Jahr"));
    public static ColumnFunction StartOfYear { get; } = Dated("StartOfYear", Day, false, "Start of Year", "Jahresanfang", ("", "")).OfItsType();
    public static ColumnFunction EndOfYear { get; } = Dated("EndOfYear", Day, false, "End of Year", "Jahresende", ("Calculated End of Year", "Berechnetes Jahresende")).OfItsType();
    public static ColumnFunction Month { get; } = Dated("Month", Whole, true, "Month", "Monat", ("", ""));
    public static ColumnFunction StartOfMonth { get; } = Dated("StartOfMonth", Day, false, "Start of Month", "Monatsanfang", ("", "")).OfItsType();
    public static ColumnFunction EndOfMonth { get; } = Dated("EndOfMonth", Day, false, "End of Month", "Monatsende", ("Calculated End of Month", "Berechnetes Monatsende")).OfItsType();
    public static ColumnFunction DaysInMonth { get; } = Dated("DaysInMonth", Whole, false, "Days in Month", "Tage im Monat", ("Calculated Days in Month", "Berechnete Tage im Monat"));
    public static ColumnFunction MonthName { get; } = Unnamed("Date.MonthName", Text, "Month Name", "Monatsname", ("Extracted Month Name", "Extrahierter Monatsname"));
    public static ColumnFunction Quarter { get; } = Dated("QuarterOfYear", Whole, false, "Quarter", "Quartal", ("Calculated Quarter", "Berechnetes Quartal"));
    public static ColumnFunction StartOfQuarter { get; } = Dated("StartOfQuarter", Day, false, "Start of Quarter", "Quartalsanfang", ("", "")).OfItsType();
    public static ColumnFunction EndOfQuarter { get; } = Dated("EndOfQuarter", Day, false, "End of Quarter", "Quartalsende", ("Calculated End of Quarter", "Berechnetes Quartalsende")).OfItsType();
    public static ColumnFunction WeekOfYear { get; } = Dated("WeekOfYear", Whole, false, "Week of Year", "Woche des Jahres", ("Calculated Week of Year", "Berechnete Woche des Jahres"));
    public static ColumnFunction WeekOfMonth { get; } = Dated("WeekOfMonth", Whole, false, "Week of Month", "Woche des Monats", ("Calculated Week of Month", "Berechnete Woche des Monats"));
    public static ColumnFunction StartOfWeek { get; } = Dated("StartOfWeek", Day, false, "Start of Week", "Wochenanfang", ("", "")).OfItsType();
    public static ColumnFunction EndOfWeek { get; } = Dated("EndOfWeek", Day, false, "End of Week", "Wochenende", ("Calculated End of Week", "Berechnetes Wochenende")).OfItsType();
    public static ColumnFunction DayOfMonth { get; } = Dated("Day", Whole, true, "Day", "Tag", ("", ""));
    public static ColumnFunction DayOfWeek { get; } = Dated("DayOfWeek", Whole, false, "Day of Week", "Tag der Woche", ("", ""));
    public static ColumnFunction DayOfYear { get; } = Dated("DayOfYear", Whole, false, "Day of Year", "Tag des Jahres", ("", ""));
    public static ColumnFunction StartOfDay { get; } = Dated("StartOfDay", "type datetime", false, "Start of Day", "Tagesanfang", ("", ""));
    public static ColumnFunction EndOfDay { get; } = Dated("EndOfDay", "type datetime", false, "End of Day", "Tagesende", ("Calculated End of Day", "Berechnetes Tagesende"));
    public static ColumnFunction DayName { get; } = Unnamed("Date.DayOfWeekName", Text, "Day Name", "Name des Tags", ("Extracted Day Name", "Extrahierter Name des Tags"));

    /// <summary>A function the editor writes with the value even where it stands alone.</summary>
    static ColumnFunction Unnamed(string function, string type, string english, string german, (string, string) done) =>
        With(value => $"{function}({value})", type, false, done, ("Inserted " + english, german + " eingefügt"), (english, german));

    /// <summary>A moment with a zone by the clock of this machine ("Local Time").</summary>
    public static ColumnFunction LocalTime { get; } = Named("DateTimeZone.ToLocal", "type datetimezone", false, ("Calculated Local Time", "Berechnete Ortszeit"), ("Inserted Local Time", "Ortszeit eingefügt"), ("Local Time", "Ortszeit"));

    // --- Times --------------------------------------------------------------------------------------------------------------------

    static ColumnFunction Timed(string function, string type, string english, string german, (string, string) done) => Named(function, type, false, done, ("Inserted " + english, german + " eingefügt"), (english, german));

    /// <summary>The time of a date with a time ("Time Only").</summary>
    public static ColumnFunction TimeOnly { get; } = Timed("DateTime.Time", Clock, "Time", "Zeit", ("Extracted Time", "Extrahierte Zeit"));
    public static ColumnFunction Hour { get; } = Timed("Time.Hour", Whole, "Hour", "Stunde", ("Extracted Hour", "Extrahierte Stunde"));
    public static ColumnFunction StartOfHour { get; } = Timed("Time.StartOfHour", Clock, "Start of Hour", "Stundenanfang", ("Calculated Start of Hour", "Berechneter Stundenanfang")).OfItsType();
    public static ColumnFunction EndOfHour { get; } = Timed("Time.EndOfHour", Clock, "End of Hour", "Stundenende", ("Calculated End of Hour", "Berechnetes Stundenende")).OfItsType();
    public static ColumnFunction Minute { get; } = Timed("Time.Minute", Whole, "Minute", "Minute", ("Extracted Minute", "Extrahierte Minute"));
    public static ColumnFunction Second { get; } = Timed("Time.Second", Decimal, "Second", "Sekunde", ("Extracted Second", "Extrahierte Sekunde"));

    // --- Lengths of time ------------------------------------------------------------------------------------------------------------

    public static ColumnFunction Days { get; } = Timed("Duration.Days", Whole, "Days", "Tage", ("Extracted Days", "Extrahierte Tage"));
    public static ColumnFunction Hours { get; } = Timed("Duration.Hours", Whole, "Hours", "Stunden", ("Extracted Hours", "Extrahierte Stunden"));
    public static ColumnFunction Minutes { get; } = Timed("Duration.Minutes", Whole, "Minutes", "Minuten", ("Extracted Minutes", "Extrahierte Minuten"));
    public static ColumnFunction Seconds { get; } = Timed("Duration.Seconds", Decimal, "Seconds", "Sekunden", ("Extracted Seconds", "Extrahierte Sekunden"));

    /// <summary>The whole length in years of 365 days.</summary>
    public static ColumnFunction TotalYears { get; } = With(value => $"Duration.TotalDays({value}) / 365", Decimal, false, ("Calculated Total Years", "Berechnete Jahre insgesamt"), ("Inserted Total Years", "Jahre insgesamt eingefügt"), ("Total Years", "Jahre insgesamt"));
    public static ColumnFunction TotalDays { get; } = Timed("Duration.TotalDays", Decimal, "Total Days", "Tage insgesamt", ("Calculated Total Days", "Berechnete Tage insgesamt"));
    public static ColumnFunction TotalHours { get; } = Timed("Duration.TotalHours", Decimal, "Total Hours", "Stunden insgesamt", ("Calculated Total Hours", "Berechnete Stunden insgesamt"));
    public static ColumnFunction TotalMinutes { get; } = Timed("Duration.TotalMinutes", Decimal, "Total Minutes", "Minuten insgesamt", ("Calculated Total Minutes", "Berechnete Minuten insgesamt"));
    public static ColumnFunction TotalSeconds { get; } = Timed("Duration.TotalSeconds", Decimal, "Total Seconds", "Sekunden insgesamt", ("Calculated Total Seconds", "Berechnete Sekunden insgesamt"));
}

/// <summary>What is worked out of several columns of a row (<see cref="QueryEditor.AddCalculation"/>).</summary>
public enum ColumnCalculation
{
    Addition,
    Multiplication,
    Subtraction,
    Division,
    IntegerDivision,
    Modulo,
    /// <summary>How many percent of the second column the first is.</summary>
    PercentOf,
    /// <summary>The days between two dates.</summary>
    DateDifference,
}

// The commands for the values of columns.
public sealed partial class QueryEditor
{
    /// <summary>Works something out of each value of columns, and puts it in the value's place (the commands of "Transform").</summary>
    public QueryStep Transform(ColumnFunction function, params string[] columns)
    {
        ArgumentNullException.ThrowIfNull(function);
        var general = function;
        var isShort = true;
        List<string> pairs = [];
        foreach (var column in Checked(columns))
        {
            function = general.For(TypeOf(column));
            var type = function.Type == null ? "" : ", " + function.Type;
            var isOther = function.TakesTexts && !HoldsTexts(column);
            var isNamed = function.Function != null && !isOther;
            // The editor sets no blank before the names of functions alone, nor before the one that reads dates.
            isShort &= isNamed || general == ColumnFunction.ParseDate;
            pairs.Add($"{{{Quoted(column)}, {(isNamed ? function.Function : "each " + function.Of(isOther ? $"Text.From(_, {Region})" : "_"))}{type}}}");
        }
        return Write(Word(function.Done.English, function.Done.German), input => $"Table.TransformColumns({input},{(isShort ? "" : " ")}{{{string.Join(", ", pairs)}}})");
    }

    /// <summary>Adds a column with what is worked out of each value of another (the commands of "Add Column").</summary>
    /// <param name="function">What is worked out.</param>
    /// <param name="column">The other column.</param>
    /// <param name="name">The name of the new one; null for that Excel gives it ("Year", "First Characters").</param>
    public QueryStep AddColumn(ColumnFunction function, string column, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(function);
        _ = Checked(column);
        function = function.For(TypeOf(column));
        var value = function.TakesTexts && !HoldsTexts(column) ? $"Text.From({Field(column)}, {Region})" : Field(column);
        name = NewColumn(name ?? Word(function.Column.English, function.Column.German));
        var type = function.Type == null ? "" : ", " + function.Type;
        return Write(Word(function.Added.English, function.Added.German), input => $"Table.AddColumn({input}, {Quoted(name)}, each {function.Of(value)}{type})");
    }

    /// <summary>Adds a column with what is worked out of several of a row ("Standard" with several columns chosen, "Subtract Days").</summary>
    /// <param name="calculation">What is worked out; sums and products take any number of columns, all others two.</param>
    /// <param name="columns">The columns, in the order they were chosen.</param>
    public QueryStep AddCalculation(ColumnCalculation calculation, params string[] columns)
    {
        var fields = Checked(columns).Select(Field).ToList();
        if (fields.Count < 2 || fields.Count > 2 && calculation is not (ColumnCalculation.Addition or ColumnCalculation.Multiplication))
            throw new InvalidOperationException($"{calculation} takes two columns.");
        var (a, b) = (fields[0], fields[1]);
        var (english, german, text, type) = calculation switch
        {
            ColumnCalculation.Addition => ("Addition", "Addition", string.Join(" + ", fields), "type number"),
            ColumnCalculation.Multiplication => ("Multiplication", "Multiplikation", string.Join(" * ", fields), "type number"),
            ColumnCalculation.Subtraction => ("Subtraction", "Subtraktion", $"{a} - {b}", "type number"),
            ColumnCalculation.Division => ("Division", "Division", $"{a} / {b}", "type number"),
            ColumnCalculation.IntegerDivision => ("Integer-Division", "Ganzzahldivision", $"Number.IntegerDivide({a}, {b})", "Int64.Type"),
            ColumnCalculation.Modulo => ("Modulo", "Modulo", $"Number.Mod({a}, {b})", "type number"),
            ColumnCalculation.PercentOf => ("Percent Of", "Prozentsatz von", $"{a} / {b} * 100", "type number"),
            ColumnCalculation.DateDifference => ("Subtraction", "Subtraktion", $"Duration.Days({a} - {b})", "Int64.Type"),
            _ => throw new ArgumentOutOfRangeException(nameof(calculation)),
        };
        var step = calculation == ColumnCalculation.DateDifference ? Word("Inserted Date Subtraction", "Datumssubtraktion eingefügt") : Word("Inserted " + english, german + " eingefügt");
        var name = NewColumn(Word(english, german));
        return Write(step, input => $"Table.AddColumn({input}, {Quoted(name)}, each {text}, {type})");
    }

    /// <summary>Adds a column with a statistic of several of a row ("Statistics" with several columns chosen).</summary>
    public QueryStep AddCalculation(ColumnStatistic statistic, params string[] columns)
    {
        var fields = $"{{{string.Join(", ", Checked(columns).Select(Field))}}}";
        var (english, german) = statistic switch
        {
            ColumnStatistic.Sum => ("Sum", "Summe"),
            ColumnStatistic.Minimum => ("Minimum", "Minimum"),
            ColumnStatistic.Maximum => ("Maximum", "Maximum"),
            ColumnStatistic.Median => ("Median", "Median"),
            ColumnStatistic.Average => ("Average", "Mittelwert"),
            ColumnStatistic.StandardDeviation => ("Standard Deviation", "Standardabweichung"),
            ColumnStatistic.Count => ("Count", "Anzahl"),
            ColumnStatistic.DistinctCount => ("Distinct Count", "Diskrete Anzahl"),
            _ => throw new ArgumentOutOfRangeException(nameof(statistic)),
        };
        var (made, type) = statistic switch
        {
            ColumnStatistic.DistinctCount => ($"List.NonNullCount(List.Distinct({fields}))", "Int64.Type"),
            ColumnStatistic.Count => ($"List.NonNullCount({fields})", "Int64.Type"),
            _ => ($"{FunctionOf(statistic, false)}({fields})", "type number"),
        };
        var name = NewColumn(Word(english, german));
        return Write(Word("Inserted " + english, german + " eingefügt"), input => $"Table.AddColumn({input}, {Quoted(name)}, each {made}, {type})");
    }

    /// <summary>Makes one column of a date and a time ("Combine Date and Time" of "Transform").</summary>
    public QueryStep MergeDateAndTime(string date, string time, string? name = null)
    {
        var columns = ListOf(Checked([date, time]));
        name ??= Word("Merged", "Zusammengeführt");
        return Write(Word("Merged Date and Time", "Zusammengeführtes Datum und Uhrzeit"), input => $"Table.CombineColumns({input}, {columns}, (columns) => List.First(columns) & List.Last(columns), {Quoted(name)})");
    }
}
