using System.Globalization;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Databases;

// The values of a database as cells hold them, there and back.
static partial class DatabaseSheets
{
    /// <summary>What a cell holds of a value: bytes that are a picture as one, other bytes as a line that says how many they are and which.</summary>
    public static CellValue Cell(object value) => value switch
    {
        byte[] bytes => CellPicture.IsPicture(bytes) ? CellValue.From(RichValue.FromPicture(bytes)) : CellValue.From($"{bytes.Length.ToString(CultureInfo.InvariantCulture)} bytes {Convert.ToHexStringLower(SHA256.HashData(bytes).AsSpan(0, 6))}"),
        _ => SourceCells.Of(value),
    };

    /// <summary>What a cell means in a column of a type; null where it is no value of that.</summary>
    public static object? Value(CellValue cell, DatabaseColumn column, Worksheet sheet, int row, int place)
    {
        if (cell.Rich?.Picture is { } picture)
            return column.Type == DatabaseType.Bytes ? picture.Data : null;
        if (cell.IsEmpty || cell.IsError)
            return null;
        var (number, text) = (cell.IsNumber ? cell.Number : cell.IsLogical ? cell.Logical ? 1 : 0 : (double?)null, cell.IsText ? cell.Text.Trim() : null);
        if (text != null && column.Type is DatabaseType.Whole or DatabaseType.Decimal or DatabaseType.Real && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var written) && double.IsFinite(written))
            number = written;
        switch (column.Type)
        {
            case DatabaseType.Text:
                return cell.IsText ? cell.Text : sheet.Text(row, place);
            case DatabaseType.Whole:
                return number is { } whole && whole == Math.Floor(whole) && whole is >= long.MinValue and < long.MaxValue ? (decimal)new BigInteger(whole) : null;
            case DatabaseType.Decimal:
                if (number is not { } said || Math.Abs(said) >= 7e27)
                    return null;
                var value = said == Math.Floor(said) ? (decimal)new BigInteger(said) : (decimal)said;
                // A column whose type says no size takes a number as it is (measured).
                return column.IsFree ? value : Odf.OdfStatement.Scaled(Math.Round(value, Math.Min(28, column.Digits), MidpointRounding.AwayFromZero), column.Digits);
            case DatabaseType.Real:
                return number;
            case DatabaseType.Logical:
                return cell.IsLogical ? cell.Logical : text != null ? text.ToUpperInvariant() switch { "TRUE" => true, "FALSE" => false, _ => null } : number is 0 or 1 ? number == 1 : null;
            case DatabaseType.Date or DatabaseType.Moment:
                var moment = text != null ? DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var read) ? read : null : cell.IsNumber ? Moment(cell.Number, sheet.Workbook) : null;
                return column.Type == DatabaseType.Date ? moment?.Date : moment;
            case DatabaseType.Time:
                return text != null ? TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out var time) ? time : null
                    : cell.IsNumber && Math.Abs(cell.Number) < 1e6 ? TimeSpan.FromMilliseconds(Math.Round((cell.Number - (cell.Number is >= 0 and < 1 ? 0 : Math.Floor(cell.Number))) * 86_400_000)) : null;
            default:
                // Bytes are written into a cell as their hexadecimal digits; any other text is kept as its own bytes.
                if (text == null)
                    return Encoding.UTF8.GetBytes(sheet.Text(row, place));
                return text.Length % 2 == 0 && text.Length > 0 && text.All(char.IsAsciiHexDigit) ? Convert.FromHexString(text) : Encoding.UTF8.GetBytes(cell.Text);
        }
    }

    /// <summary>Whether two values are the same to the last digit and byte.</summary>
    public static bool Same(object? one, object? other) => (one, other) switch
    {
        (null, null) => true,
        (decimal a, decimal b) => a == b && a.Scale == b.Scale,
        (double a, double b) => a.Equals(b),
        (byte[] a, byte[] b) => ReferenceEquals(a, b) || a.AsSpan().SequenceEqual(b),
        (null, _) or (_, null) => false,
        _ => one.Equals(other),
    };

    /// <summary>The moment a cell's number means, in the workbook's calendar; null for one no calendar has.</summary>
    static DateTime? Moment(double number, Workbook book)
    {
        if (number is < 0 or >= 2958466)
            return null;
        // Excel's calendar has a 29 February 1900 no other has.
        var days = book.Date1904 ? number + 1462 : number < 60 ? number + 1 : number;
        return new DateTime(1899, 12, 30).AddDays(Math.Floor(days)).AddMilliseconds(Math.Round((days - Math.Floor(days)) * 86_400_000));
    }
}
