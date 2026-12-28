using System.Globalization;
using System.Text;

namespace FreeSlate.Odf;

// A backup of Firebird: records one after the other, each with its kind and what is said of it - a number, its length, its bytes - up to a 0.
sealed partial class OdfDatabase
{
    /// <summary>The kinds of records that matter: a table and its columns, its rows, the long texts and pictures of a row, the end.</summary>
    const int Relation = 3, Field = 4, Data = 6, Long = 7, RelationData = 8, RelationEnd = 9, Finish = 10;

    /// <summary>A column of a backup: its type by Firebird's number, how many bytes it takes, the decimal places, what a long one holds.</summary>
    sealed record Stored(string Name, int Type, int Length, int Scale, int Subtype, int Position);

    void Firebird(byte[] file)
    {
        var reader = new Bytes(file, 0, file.Length);
        var stored = new Dictionary<string, (DatabaseTable Table, List<Stored> Columns)>(StringComparer.Ordinal);
        (DatabaseTable Table, List<Stored> Columns)? defined = null, filled = null;
        while (!reader.Over)
        {
            var kind = reader.Byte();
            if (kind == Finish)
                break;
            switch (kind)
            {
                case Relation:
                    var said = Attributes(reader);
                    if (said.TryGetValue(1, out var named))
                    {
                        var name = Encoding.UTF8.GetString(named).TrimEnd();
                        defined = (new DatabaseTable(name), []);
                        // A view (its text is said) and the tables of the database itself have no rows of the user's.
                        if (!name.Contains('$', StringComparison.Ordinal))
                            stored[name] = defined.Value;
                    }
                    break;
                case Field:
                    var column = Attributes(reader);
                    if (defined is var (_, columns) && column.TryGetValue(1, out var called))
                        columns.Add(new(Encoding.UTF8.GetString(called).TrimEnd(), Whole(column, 8), Whole(column, 10), Whole(column, 9), Whole(column, 11), Whole(column, 13)));
                    break;
                case RelationData:
                    filled = Attributes(reader).TryGetValue(1, out var which) && stored.TryGetValue(Encoding.UTF8.GetString(which).TrimEnd(), out var known) ? known : null;
                    break;
                case Data:
                    if (Record(reader) is not { } bytes)
                        return;
                    if (filled is var (table, of) && table.Rows.Count < MaxRows)
                        table.Rows.Add(Decoded(bytes, of));
                    break;
                case Long:
                    if (!LongValue(reader, filled))
                        return;
                    break;
                case RelationEnd:
                    defined = filled = null;
                    break;
                default:
                    Attributes(reader);
                    break;
            }
        }
        foreach (var (table, columns) in stored.Values.Where(s => s.Columns.Count > 0))
        {
            // The rows have their values in the order of the records; the table shows its columns by their places.
            var order = Enumerable.Range(0, columns.Count).OrderBy(i => columns[i].Position).ToArray();
            table.Columns.AddRange(order.Select(i => new DatabaseColumn(columns[i].Name, columns[i] switch
            {
                { Scale: < 0 } => DatabaseType.Decimal, { Type: 7 or 8 or 16 or 26 } => DatabaseType.Whole, { Type: 10 or 11 or 27 } => DatabaseType.Real, { Type: 12 } => DatabaseType.Date, { Type: 13 } => DatabaseType.Time,
                { Type: 35 } => DatabaseType.Moment, { Type: 23 } => DatabaseType.Logical, { Type: 261, Subtype: not 1 } => DatabaseType.Bytes, _ => DatabaseType.Text,
            }, Math.Max(0, -columns[i].Scale), columns[i].Length)));
            for (var r = 0; r < table.Rows.Count; r++)
                table.Rows[r] = [.. order.Select(i => table.Rows[r][i])];
            Tables.Add(table);
        }
    }

    /// <summary>What is said of a record, by number.</summary>
    static Dictionary<int, byte[]> Attributes(Bytes reader)
    {
        var result = new Dictionary<int, byte[]>();
        while (!reader.Over && reader.Byte() is > 0 and var number)
            result[number] = reader.Take(reader.Byte()).ToArray();
        return result;
    }

    static int Whole(Dictionary<int, byte[]> said, int number) =>
        said.TryGetValue(number, out var bytes) && bytes.Length == 4 ? bytes[0] | bytes[1] << 8 | bytes[2] << 16 | bytes[3] << 24 : 0;

    /// <summary>
    /// A row's bytes: how long they are and how long they are when they are written for any computer, then packed - a count of bytes that
    /// follow, or below zero of how often the next one stands.
    /// </summary>
    static byte[]? Record(Bytes reader)
    {
        var length = 0;
        while (!reader.Over && reader.Byte() is > 0 and var number)
        {
            if (number != 2)
            {
                var said = reader.Take(reader.Byte());
                if (number is 1 or 17 && said.Length == 4)
                    length = said[0] | said[1] << 8 | said[2] << 16 | said[3] << 24;
                continue;
            }
            if (length is <= 0 or > 1 << 24)
                return null;
            var result = new byte[length];
            for (var at = 0; at < length && !reader.Over;)
            {
                var count = (sbyte)reader.Byte();
                if (count > 0)
                {
                    var taken = reader.Take(Math.Min(count, length - at));
                    taken.CopyTo(result.AsSpan(at));
                    at += taken.Length;
                }
                else if (count < 0)
                {
                    var repeated = Math.Min(-count, length - at);
                    result.AsSpan(at, repeated).Fill(reader.Byte());
                    at += repeated;
                }
            }
            return result;
        }
        return null;
    }

    /// <summary>The values of a row, each filled up to four bytes, and after them for each whether it is there.</summary>
    static object?[] Decoded(byte[] bytes, List<Stored> columns)
    {
        var reader = new Bytes(bytes, 0, bytes.Length);
        var row = new object?[columns.Count];
        string Text(int count)
        {
            var text = Encoding.UTF8.GetString(reader.Take(count));
            reader.Take((4 - count % 4) % 4);
            return text;
        }
        for (var i = 0; i < row.Length; i++)
        {
            object Number(decimal value) => columns[i].Scale is < 0 and >= -28 ? value / (decimal)Math.Pow(10, -columns[i].Scale) : value;
            // Days are counted from 17 November 1858, times in tenths of a thousandth of a second.
            static DateTime Day(int days) => days is > -678_000 and < 2_970_000 ? new DateTime(1858, 11, 17).AddDays(days) : default;
            row[i] = columns[i].Type switch
            {
                7 or 8 => Number(reader.Int()), 16 => Number(reader.Long()), 10 => (double)BitConverter.Int32BitsToSingle(reader.Int()), 27 or 11 => BitConverter.Int64BitsToDouble(reader.Long()),
                12 => Day(reader.Int()), 13 => TimeSpan.FromMilliseconds((uint)reader.Int() / 10.0), 35 => Day(reader.Int()).AddMilliseconds((uint)reader.Int() / 10.0),
                14 => Text(columns[i].Length).TrimEnd(' '), 37 => Text(Math.Clamp(reader.Int(), 0, bytes.Length)), 23 => reader.Take(4) is [not 0, ..],
                26 => (double)new System.Numerics.BigInteger(reader.Take(16), isBigEndian: true) * Math.Pow(10, columns[i].Scale), 261 => reader.Take(8) is var _ ? null : null, _ => null,
            };
        }
        for (var i = 0; i < row.Length; i++)
        {
            if (reader.Int() != 0)
                row[i] = null;
        }
        return row;
    }

    /// <summary>A long text or picture of the row before: which column's, and its pieces, each behind its length.</summary>
    static bool LongValue(Bytes reader, (DatabaseTable Table, List<Stored> Columns)? of)
    {
        var (column, pieces) = (0, 0);
        while (!reader.Over && reader.Byte() is > 0 and var number)
        {
            if (number != 5)
            {
                var said = reader.Take(reader.Byte());
                var value = said.Length == 4 ? said[0] | said[1] << 8 | said[2] << 16 | said[3] << 24 : 0;
                if (number == 1)
                    column = value;
                else if (number == 3)
                    pieces = value;
                continue;
            }
            using var all = new MemoryStream();
            for (var i = 0; i < pieces; i++)
            {
                if (reader.Over || all.Length > 1 << 28)
                    return false;
                all.Write(reader.Take(reader.Byte() | reader.Byte() << 8));
            }
            if (of is var (table, columns) && table.Rows.Count > 0 && column >= 0 && column < columns.Count && columns[column].Type == 261)
                table.Rows[^1][column] = columns[column].Subtype == 1 ? Encoding.UTF8.GetString(all.ToArray()) : all.ToArray();
            return true;
        }
        return true;
    }
}
