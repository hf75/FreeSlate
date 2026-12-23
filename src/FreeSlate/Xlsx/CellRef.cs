using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Xlsx;

/// <summary>The size of a sheet's grid: rows and columns are counted from zero, the row Excel calls 1 is row 0.</summary>
public static class Grid
{
    /// <summary>The rows of a sheet, 1,048,576.</summary>
    public const int Rows = 1 << 20;

    /// <summary>The columns of a sheet, 16,384 (A to XFD).</summary>
    public const int Columns = 1 << 14;

    /// <summary>The cells of a sheet in one number each, row by row: what keys tables of cells.</summary>
    internal static long Key(int row, int column) => ((long)row << 14) | (uint)column;

    /// <summary>The cell of a key.</summary>
    internal static CellRef Cell(long key) => new((int)(key >> 14), (int)(key & (Columns - 1)));
}

/// <summary>A cell's place on a sheet: its row and column, counted from zero; written as Excel writes it, "B3" for row 2, column 1.</summary>
public readonly record struct CellRef(int Row, int Column) : IComparable<CellRef>
{
    /// <summary>Whether the place is on the grid.</summary>
    public bool IsValid => (uint)Row < Grid.Rows && (uint)Column < Grid.Columns;

    /// <summary>The place a text in A1 notation names ("B3", also with the dollar signs of an absolute reference).</summary>
    /// <exception cref="FormatException">The text names no cell.</exception>
    public static CellRef Parse(ReadOnlySpan<char> text) =>
        TryParse(text, out var cell) ? cell : throw new FormatException($"'{text}' names no cell.");

    /// <summary>Reads a place in A1 notation ("B3", "$B$3"); letters in either case.</summary>
    public static bool TryParse(ReadOnlySpan<char> text, out CellRef cell)
    {
        cell = default;
        var i = 0;
        if (i < text.Length && text[i] == '$')
            i++;
        var column = 0;
        var letters = 0;
        for (; i < text.Length; i++, letters++)
        {
            var c = text[i] | 0x20;
            if (c is < 'a' or > 'z' || text[i] > 'z')
                break;
            column = column * 26 + (c - 'a' + 1);
            if (column > Grid.Columns)
                return false;
        }
        if (letters == 0)
            return false;
        if (i < text.Length && text[i] == '$')
            i++;
        var row = 0;
        var digits = 0;
        for (; i < text.Length; i++, digits++)
        {
            var d = text[i] - '0';
            if ((uint)d > 9 || digits == 0 && d == 0)
                return false;
            row = row * 10 + d;
            if (row > Grid.Rows)
                return false;
        }
        if (digits == 0)
            return false;
        cell = new CellRef(row - 1, column - 1);
        return true;
    }

    /// <summary>A column's letters: "A" for column 0, "XFD" for the last.</summary>
    public static string ColumnName(int column)
    {
        Span<char> buffer = stackalloc char[8];
        return new string(buffer[..WriteColumn(buffer, column)]);
    }

    /// <summary>A column's number from its letters, -1 where they name none.</summary>
    public static int ColumnIndex(ReadOnlySpan<char> letters)
    {
        var column = 0;
        if (letters.Length is 0 or > 3)
            return -1;
        foreach (var letter in letters)
        {
            var c = letter | 0x20;
            if (c is < 'a' or > 'z' || letter > 'z')
                return -1;
            column = column * 26 + (c - 'a' + 1);
        }
        return column <= Grid.Columns ? column - 1 : -1;
    }

    internal static int WriteColumn(Span<char> buffer, int column)
    {
        var n = column + 1;
        var length = n > 702 ? 3 : n > 26 ? 2 : 1;
        for (var i = length - 1; i >= 0; i--)
        {
            n--;
            buffer[i] = (char)('A' + n % 26);
            n /= 26;
        }
        return length;
    }

    /// <summary>Writes the place in A1 notation and returns the number of characters.</summary>
    internal int Write(Span<char> buffer)
    {
        var length = WriteColumn(buffer, Column);
        (Row + 1).TryFormat(buffer[length..], out var digits, default, System.Globalization.CultureInfo.InvariantCulture);
        return length + digits;
    }

    public int CompareTo(CellRef other) => Row != other.Row ? Row.CompareTo(other.Row) : Column.CompareTo(other.Column);

    /// <summary>The place in A1 notation, "B3".</summary>
    public override string ToString()
    {
        Span<char> buffer = stackalloc char[16];
        return new string(buffer[..Write(buffer)]);
    }
}

/// <summary>
/// A rectangle of cells: its first and last row and column, counted from zero and both included; written as Excel
/// writes it, "B3:D7", whole columns as "B:D" and whole rows as "3:7".
/// </summary>
public readonly partial record struct RangeRef(int Row, int Column, int LastRow, int LastColumn)
{
    public RangeRef(CellRef cell) : this(cell.Row, cell.Column, cell.Row, cell.Column) { }

    public RangeRef(CellRef first, CellRef last)
        : this(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column), Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column)) { }

    public CellRef First => new(Row, Column);
    public CellRef Last => new(LastRow, LastColumn);
    public int Rows => LastRow - Row + 1;
    public int Columns => LastColumn - Column + 1;

    /// <summary>The number of cells, over two billion for a whole sheet.</summary>
    public long Count => (long)Rows * Columns;

    public bool IsSingleCell => Row == LastRow && Column == LastColumn;
    public bool IsWholeColumns => Row == 0 && LastRow == Grid.Rows - 1;
    public bool IsWholeRows => Column == 0 && LastColumn == Grid.Columns - 1;

    public bool Contains(int row, int column) => row >= Row && row <= LastRow && column >= Column && column <= LastColumn;
    public bool Contains(CellRef cell) => Contains(cell.Row, cell.Column);
    public bool Contains(RangeRef other) => other.Row >= Row && other.LastRow <= LastRow && other.Column >= Column && other.LastColumn <= LastColumn;

    public bool Intersects(RangeRef other) =>
        other.Row <= LastRow && other.LastRow >= Row && other.Column <= LastColumn && other.LastColumn >= Column;

    /// <summary>The cells two rectangles share, null where they share none.</summary>
    public RangeRef? Intersect(RangeRef other) =>
        Intersects(other)
            ? new RangeRef(Math.Max(Row, other.Row), Math.Max(Column, other.Column), Math.Min(LastRow, other.LastRow), Math.Min(LastColumn, other.LastColumn))
            : null;

    /// <summary>The smallest rectangle that holds both.</summary>
    public RangeRef Union(RangeRef other) =>
        new(Math.Min(Row, other.Row), Math.Min(Column, other.Column), Math.Max(LastRow, other.LastRow), Math.Max(LastColumn, other.LastColumn));

    /// <summary>The rectangle a text names: "B3:D7", "B3", "B:D", "3:7", with or without dollar signs.</summary>
    /// <exception cref="FormatException">The text names no rectangle of cells.</exception>
    public static RangeRef Parse(ReadOnlySpan<char> text) =>
        TryParse(text, out var range) ? range : throw new FormatException($"'{text}' names no range.");

    public static bool TryParse(ReadOnlySpan<char> text, out RangeRef range)
    {
        range = default;
        var colon = text.IndexOf(':');
        if (colon < 0)
        {
            if (!CellRef.TryParse(text, out var cell))
                return false;
            range = new RangeRef(cell);
            return true;
        }
        var left = text[..colon];
        var right = text[(colon + 1)..];
        if (CellRef.TryParse(left, out var first) && CellRef.TryParse(right, out var last))
        {
            range = new RangeRef(first, last);
            return true;
        }
        if (Line(left, out var a, out var rows) && Line(right, out var b, out var alsoRows) && rows == alsoRows)
        {
            range = rows
                ? new RangeRef(Math.Min(a, b), 0, Math.Max(a, b), Grid.Columns - 1)
                : new RangeRef(0, Math.Min(a, b), Grid.Rows - 1, Math.Max(a, b));
            return true;
        }
        return false;
    }

    /// <summary>One side of "B:D" or "3:7": a column's letters or a row's number.</summary>
    static bool Line(ReadOnlySpan<char> text, out int index, out bool row)
    {
        (index, row) = (-1, false);
        if (text.Length > 0 && text[0] == '$')
            text = text[1..];
        if (text.Length == 0)
            return false;
        if (char.IsAsciiDigit(text[0]))
        {
            row = true;
            return int.TryParse(text, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var number)
                   && number >= 1 && number <= Grid.Rows && (index = number - 1) >= 0;
        }
        index = CellRef.ColumnIndex(text);
        return index >= 0;
    }

    /// <summary>Reads a list of rectangles separated by blanks, as the sheet's markup lists them (sqref).</summary>
    public static bool TryParseList(ReadOnlySpan<char> text, [NotNullWhen(true)] out List<RangeRef>? ranges)
    {
        ranges = [];
        foreach (var part in text.Split(' '))
        {
            var item = text[part];
            if (item.Length == 0)
                continue;
            if (!TryParse(item, out var range))
            {
                ranges = null;
                return false;
            }
            ranges.Add(range);
        }
        return true;
    }

    /// <summary>The rectangle as Excel writes it: "B3" for a single cell, "B3:D7", "B:D" for whole columns, "3:7" for whole rows.</summary>
    public override string ToString()
    {
        if (IsSingleCell)
            return First.ToString();
        if (IsWholeColumns && !IsWholeRows)
            return $"{CellRef.ColumnName(Column)}:{CellRef.ColumnName(LastColumn)}";
        if (IsWholeRows && !IsWholeColumns)
            return string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{Row + 1}:{LastRow + 1}");
        return $"{First}:{Last}";
    }

    /// <summary>The rectangle as the sheet's markup writes it: always with both corners where it is more than a cell ("A1:XFD1").</summary>
    internal string ToMarkup() => IsSingleCell ? First.ToString() : $"{First}:{Last}";
}
