using System.Globalization;
using System.Runtime.CompilerServices;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Mashup;

/// <summary>A range of a sheet as a table, whose cells are read as somebody goes through its rows.</summary>
/// <param name="layout">The columns.</param>
/// <param name="sheet">The sheet, loaded.</param>
/// <param name="first">The first row.</param>
/// <param name="last">The last row; one before the first for none.</param>
/// <param name="columns">The columns of the sheet, -1 for one of nulls.</param>
/// <param name="cells">What makes values of the cells.</param>
sealed class RangeTable(MTableType layout, Worksheet sheet, int first, int last, int[] columns, CellReader cells) : MTable(layout), IPicked
{
    public override IEnumerable<MRecord> Rows
    {
        get
        {
            for (var row = first; row <= last; row++)
                yield return Read(row);
        }
    }

    public override bool TryCount(out long count)
    {
        count = Math.Max(0, last - first + 1);
        return true;
    }

    public override MRecord? At(int index) => index >= 0 && index <= last - first ? Read(first + index) : null;

    MRecord Read(int number)
    {
        var values = new MReference[columns.Length];
        if (sheet.Cells.Row(number) is not { Count: > 0 } row)
            Array.Fill(values, MNull.Value);
        else
        {
            for (var i = 0; i < values.Length; i++)
                values[i] = columns[i] >= 0 && row.Find(columns[i]) is >= 0 and var at ? cells.Value(in row.Items[at]) : MNull.Value;
        }
        return new MRecord(Columns, values);
    }

    public override MList Column(int column) =>
        Columns.Count == 1 ? base.Column(column) : Pick(MTableType.Of(MRecordType.Exactly(MKeys.Of([Columns[column]]), [Layout.Row.Fields[column]], false)), [column]).Column(0);

    public MTable Pick(MTableType layout, int[] places) => new RangeTable(layout, sheet, first, last, Array.ConvertAll(places, p => p < 0 ? -1 : columns[p]), cells);
}

/// <summary>
/// Makes values of cells. A cell has a number, a text, a logical value or an error; whether a number is a day is for its
/// format to say. Excel reads files with one part of it and the workbook that is open with another, and the two differ:
/// <list type="bullet">
/// <item>In files (measured with 90 formats) the letters of a format decide, wherever they stand, without what is quoted,
/// escaped or in brackets: one with m and y or d shows days, so its number is a date, or a moment where it is not a whole
/// one; one with m and h or s shows moments; all others are numbers ("yyyy", "[h]:mm", "d h"). A number in a cell for
/// texts ("@") is a text.</item>
/// <item>In the workbook that is open the first part of the format decides: if it has a year, a month or a day the number is a
/// moment ("yyyy", "d h"), if it has only hours and less it stays a number ("h:mm").</item>
/// </list>
/// </summary>
/// <param name="book">The workbook.</param>
/// <param name="isLive">Whether it is the workbook the formulas stand in.</param>
sealed class CellReader(Workbook book, bool isLive)
{
    /// <summary>What a format makes of a number.</summary>
    enum Shows : byte
    {
        Unknown,
        Number,
        Day,
        Moment,
        Text,
    }

    static readonly MReference Failed = MDelayed.Failed(MException.Format("The cell holds an error.", null));

    /// <summary>By the number of a style.</summary>
    Shows[] shows = [];

    public MReference Value(in Cell cell)
    {
        var value = cell.Value;
        switch (value.Kind)
        {
            case ValueKind.Number:
                return Number(value.Number, cell.Style);
            case ValueKind.Text:
                return MText.Of(value.Text);
            case ValueKind.Logical:
                return MLogical.Of(value.Logical);
            case ValueKind.Error:
                return Failed;
            default:
                return MNull.Value;
        }
    }

    MValue Number(double number, int style)
    {
        var shown = Of(style);
        if (shown == Shows.Number)
            return Number(number);
        // Excel gives the text the file has the number in; it is not kept here, but is mostly the shortest that is the number.
        if (shown == Shows.Text)
            return MText.Of(number.ToString("R", CultureInfo.InvariantCulture));
        return Moment(number) is not { } moment ? Number(book.Date1904 ? number + DateSerial.Shift1904 : number)
            : shown == Shows.Day && moment.TimeOfDay == TimeSpan.Zero ? new MDate(DateOnly.FromDateTime(moment)) : new MDateTime(moment);
    }

    /// <summary>
    /// A number of a cell. Files write numbers with up to 17 digits, and Excel reads those of more than 15 as decimal ones, so
    /// that none is lost: a third has the text "0.3333333333333333". In the workbook that is open they are doubles.
    /// </summary>
    MNumber Number(double number)
    {
        if (Math.Abs(number) < 1e15 && Math.Floor(number) == number)
            return MNumber.Of((long)number);
        if (isLive || !(Math.Abs(number) is < 7.9e28 and >= 1e-28))
            return MNumber.Of(number);
        var exact = (decimal)number;
        return (double)exact == number || decimal.TryParse(number.ToString("R", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out exact)
            ? MNumber.FromText(exact, number) : MNumber.Of(number);
    }

    /// <summary>
    /// The moment of a number, rounded to thousandths of a second; null where no calendar has one. Days are counted from 30
    /// December 1899, the time of a day before it goes forward all the same (-1.25 is 6 o'clock on 29 December); in a file the
    /// first 60 days are one later, as Excel's sheets show them (1 is 1 January 1900).
    /// </summary>
    DateTime? Moment(double number)
    {
        if (book.Date1904)
            number += DateSerial.Shift1904;
        if (!isLive && number is >= 0 and < 61)
            number++;
        return number > -657435 && number * TimeSpan.MillisecondsPerDay + 0.5 < 2958466.0 * TimeSpan.MillisecondsPerDay ? DateTime.FromOADate(number) : null;
    }

    /// <summary>Whether a range has a number that is to be shown as a day of no calendar.</summary>
    public bool HasNoDay(Worksheet sheet, RangeRef range)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            foreach (ref readonly var cell in row.Cells)
            {
                if (cell.Column >= range.Column && cell.Column <= range.LastColumn && cell.Value is { Kind: ValueKind.Number, Number: var number } && Of(cell.Style) == Shows.Moment && Moment(number) == null)
                    return true;
            }
        }
        return false;
    }

    /// <summary>The types of columns: that of all values of a column where they are of one kind, any where they are not or where it has none.</summary>
    public MType[] Types(Worksheet sheet, int first, int last, int[] columns)
    {
        var found = new MType?[columns.Length];
        var open = columns.Length;
        for (var r = first; r <= last && open > 0; r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            for (var i = 0; i < columns.Length; i++)
            {
                if (ReferenceEquals(found[i], MType.Any) || row.Find(columns[i]) is not (>= 0 and var at) || Type(in row.Items[at]) is not { } type)
                    continue;
                if (found[i] == null)
                    found[i] = type;
                else if (!ReferenceEquals(found[i], type))
                {
                    found[i] = MType.Any;
                    open--;
                }
            }
        }
        return Array.ConvertAll(found, t => t ?? MType.Any);
    }

    static readonly MType Numbers = MType.Number.Nullable, Texts = MType.Text.Nullable, Logicals = MType.Logical.Nullable, Dates = MType.Date.Nullable, Moments = MType.DateTime.Nullable;

    MType? Type(in Cell cell)
    {
        var value = cell.Value;
        return value.Kind switch
        {
            ValueKind.Text => Texts,
            ValueKind.Logical => Logicals,
            ValueKind.Number when Of(cell.Style) == Shows.Number => Numbers,
            ValueKind.Number => Number(value.Number, cell.Style) switch { MDate => Dates, MDateTime => Moments, MText => Texts, _ => Numbers },
            _ => null,
        };
    }

    Shows Of(int style)
    {
        if ((uint)style >= (uint)shows.Length)
            Array.Resize(ref shows, Math.Max(style + 1, 64));
        ref var known = ref shows[style];
        return known != Shows.Unknown ? known : known = Find(book.Styles.Format(book.Styles.CellFormat(style).NumberFormatId, book.Culture));
    }

    Shows Find(NumberFormat format)
    {
        if (isLive)
            return format.SystemSection is { } section && section.Tokens.Any(t => t.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Era or TokenKind.EraYear or TokenKind.Buddhist) ? Shows.Moment : Shows.Number;
        if (format.IsText)
            return Shows.Text;
        var letters = Letters(format.Code);
        return !letters.Contains('m') ? Shows.Number : letters.Contains('h') || letters.Contains('s') ? Shows.Moment : letters.Contains('y') || letters.Contains('d') ? Shows.Day : Shows.Number;
    }

    /// <summary>The letters of a format's code that are not there for themselves, small.</summary>
    static string Letters(string code)
    {
        var letters = new System.Text.StringBuilder();
        for (var i = 0; i < code.Length; i++)
        {
            switch (code[i])
            {
                case '"':
                    i = code.IndexOf('"', i + 1) is >= 0 and var close ? close : code.Length;
                    break;
                case '[':
                    i = code.IndexOf(']', i + 1) is >= 0 and var end ? end : code.Length;
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case 'A' or 'a' when code.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase):
                    i += 4;
                    break;
                case var letter when char.IsAsciiLetter(letter):
                    letters.Append(char.ToLowerInvariant(letter));
                    break;
            }
        }
        return letters.ToString();
    }
}

/// <summary>A table that finds a row by a key in a way of its own (<c>table{[Name = "x"]}</c>).</summary>
interface IKeyed
{
    /// <summary>Looks for the row of a key. False where the key is none it knows better than others.</summary>
    /// <param name="key">The columns and what they have to hold.</param>
    /// <param name="optional">Whether there may be none (<c>table{…}?</c>); otherwise a key that fits no row is an error.</param>
    /// <param name="row">The row, null for none.</param>
    bool TryFind(MRecord key, bool optional, out MRecord? row);
}
