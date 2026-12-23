namespace FreeSlate.Mashup;

/// <summary>
/// The functions the language has words for (#date, #table and their like), and those about errors and expressions, as
/// Excel's answers show them (questions/m/evaluation.txt).
/// </summary>
static class LanguageLibrary
{
    public static void Add(LibraryBuilder to)
    {
        foreach (var (name, type) in MType.Named)
            to.Value(name, type);

        to.Function("#date", "(year as number, month as number, day as number) as date", c => new MDate(DateOnly.FromDateTime(Day(c))));
        to.Function("#time", "(hour as number, minute as number, second as number) as time", c => TimeOf(c, 0));
        to.Function("#datetime", "(year as number, month as number, day as number, hour as number, minute as number, second as number) as any", c => new MDateTime(Moment(c)));
        to.Function("#datetimezone",
            "(year as number, month as number, day as number, hour as number, minute as number, second as number, offsetHours as number, offsetMinutes as number) as any", MomentWithZone);
        to.Function("#duration", "(days as number, hours as number, minutes as number, seconds as number) as duration", Length);
        to.Function("#binary", "(value as any) as any", Bytes);
        to.Function("#table", "(columns as any, rows as any) as any", Table);

        to.Function("Expression.Evaluate", "(document as text, optional environment as nullable record) as any", Evaluate);
        to.Function("Expression.Constant", "(value as any) as text", c => MText.Of(MWriter.Constant(c[0])));
        to.Function("Expression.Identifier", "(name as text) as text", c => MText.Of(Syntax.MashupNames.Text(c.Text(0))));

        foreach (var group in (string[])["ItemExpression", "RowExpression"])
            to.Function(group + ".From", "(function as function) as record", c => Described(c.Callback(0)));
        to.Value("ItemExpression.Item", Tree.Item.Record);
        to.Value("RowExpression.Row", Tree.Item.Record);
        to.Function("RowExpression.Column", "(columnName as text) as record", c => Tree.Field(Tree.Item, c.Text(0)).Record);

        to.Function("Error.Record",
            "(reason as text, optional message as nullable text, optional detail as any, optional parameters as nullable list, optional errorCode as nullable text) as record",
            c => MException.RecordOf(c[0], Errors.Message(c[1], c[3]), c[2], c[1], c[3], c[4]));
    }

    /// <summary>
    /// A function as a tree of records that a source of data can read: what a call of it with an item gives. There is one
    /// for functions of formulas, but of the library's none, nor of those its functions make; splitters are told by a call
    /// (all measured).
    /// </summary>
    static MRecord Described(MFunction function)
    {
        var piece = function is Closure closure ? closure.Describe([Tree.Item]) : function.Metadata.Find("Text.ToText") != null ? Tree.Invocation(function, [Tree.Item]) : null;
        return piece == null ? throw MException.Expression("There is no tree for what the function does.", function) : Tree.Of(piece);
    }

    // --- Dates and times ------------------------------------------------------------------------------------------

    static MException OutOfRange(string what) => MException.Expression($"The numbers make no {what}.");

    static DateTime Day(Call call)
    {
        var (year, month, day) = (call.Whole(0), call.Whole(1), call.Whole(2));
        return year is >= 1 and <= 9999 && month is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(year, month) ? new DateTime(year, month, day) : throw OutOfRange("date");
    }

    /// <summary>A time of the day; alone it may be 24:00, behind a date it may not (measured).</summary>
    static MTime TimeOf(Call call, int first)
    {
        var (hour, minute, second) = (call.Whole(first), call.Whole(first + 1), call.Number(first + 2));
        var ticks = hour * TimeSpan.TicksPerHour + minute * TimeSpan.TicksPerMinute + Seconds(call[first + 2]);
        return hour >= 0 && hour <= (first == 0 ? 24 : 23) && minute is >= 0 and < 60 && second is >= 0 and < 60 && ticks <= TimeSpan.TicksPerDay ? new MTime(new TimeSpan(ticks)) : throw OutOfRange("time of the day");
    }

    /// <summary>Seconds in tenths of a microsecond, the finest that times tell.</summary>
    static long Seconds(MValue seconds)
    {
        var number = (MNumber)seconds;
        return Math.Abs(number.Double) > 9e11 ? throw MException.Expression("The number of seconds is too large.", seconds)
            : number.TryDecimal(out var exact) ? (long)decimal.Round(exact * TimeSpan.TicksPerSecond, MidpointRounding.AwayFromZero) : 0;
    }

    static DateTime Moment(Call call) => Day(call) + TimeOf(call, 3).SinceMidnight;

    static MDateTimeZone MomentWithZone(Call call)
    {
        var offset = new TimeSpan(call.Whole(6), call.Whole(7), 0);
        try
        {
            return new MDateTimeZone(new DateTimeOffset(Moment(call), offset));
        }
        catch (ArgumentException)
        {
            throw OutOfRange("moment with a zone");
        }
    }

    /// <summary>Days, hours and minutes are whole numbers, however many; only seconds have parts.</summary>
    static MDuration Length(Call call)
    {
        var ticks = (decimal)call.Whole(0) * TimeSpan.TicksPerDay + (decimal)call.Whole(1) * TimeSpan.TicksPerHour + (decimal)call.Whole(2) * TimeSpan.TicksPerMinute + Seconds(call[3]);
        return ticks is >= long.MinValue and <= long.MaxValue ? new MDuration(new TimeSpan((long)ticks)) : throw MException.Expression("The duration is longer than one can be.");
    }

    // --- Bytes and tables -----------------------------------------------------------------------------------------

    /// <summary>#binary: bytes by their numbers, or as a text in base 64.</summary>
    static MValue Bytes(Call call) => call[0] switch
    {
        MList list => new MBinary([.. list.Values.Select(Byte)]),
        MText text => new MBinary(BinaryLibrary.OfBase64(text) ?? throw MException.Expression("The text is not in base 64.", text)),
        _ => throw MException.Format("Bytes are given as a list of numbers or a text.", call[0]),
    };

    static byte Byte(MValue value) => value is not MNumber number ? throw MException.NotOfType(value, MType.Number)
        : number.TryWhole(out var whole) && whole is >= 0 and <= 255 ? (byte)whole : throw MException.Expression("A byte is a whole number from 0 to 255.", value);

    /// <summary>
    /// #table: columns by their names, their number or a type, and the rows as lists of cells. A row that is an error, no list
    /// or of another length has an error in each of its cells (measured).
    /// </summary>
    static MTable Table(Call call)
    {
        var rows = call[1] as MList ?? throw MException.NotOfType(call[1], MType.List);
        var layout = call[0] switch
        {
            MTableType type => type,
            MType { Base: MTypeBase.Table } => MTableType.Unknown,
            MList names => MTableType.OfAny(MKeys.Of([.. names.Values.Select(n => n is MText text ? text.Text : throw MException.Expression("The names of columns are texts.", names))])),
            MNumber => MTableType.OfAny(Numbered(call.Whole(0))),
            MNull => MTableType.OfAny(Numbered(rows.Items.FirstOrDefault()?.Value is MList first ? (int)first.Count : 0)),
            _ => throw MException.Expression("Columns are given by a list of their names, their number or the type of a table.", call[0]),
        };
        var columns = layout.Columns;
        return rows.TryCount(out var count) && count <= 1000 ? MTable.Of(layout, [.. rows.Items.Select(Row)]) : MTable.Stream(layout, () => rows.Items.Select(Row));

        MRecord Row(MReference item)
        {
            MException wrong;
            try
            {
                if (item.Value is not MList list)
                    wrong = MException.NotOfType(item.Value, MType.List);
                else if (list.ToArray() is var given && given.Length == columns.Count)
                    return new MRecord(columns, given);
                else
                    wrong = MException.Expression($"The row has {given.Length} cells, the table {columns.Count} columns.", list);
            }
            catch (MException error) when (!error.EndsRun)
            {
                wrong = error;
            }
            return MRecord.Failed(columns, wrong);
        }
    }

    /// <summary>The names columns get that have none: Column1, Column2.</summary>
    internal static MKeys Numbered(int count) => MKeys.Unique([.. Enumerable.Range(1, Math.Max(count, 0)).Select(i => "Column" + i.ToString(System.Globalization.CultureInfo.InvariantCulture))]);

    // --- Expressions ----------------------------------------------------------------------------------------------

    static MValue Evaluate(Call call)
    {
        try
        {
            return call.Engine.Evaluate(call.Text(0), call[1] as MRecord ?? MRecord.Empty);
        }
        catch (Syntax.MashupSyntaxException wrong)
        {
            throw Syntax.MashupParser.IsSection(wrong.Text) ? MException.Expression("The text is a document of sections and no expression.") : Errors.Of(wrong);
        }
    }
}
