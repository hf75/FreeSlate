namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The rows of data of a table begin or end elsewhere while every cell stays where it is. Excel then has those ranges
/// follow, and only those, that lie within the table's columns, begin with its first row of data or its headers and end
/// with its last row of data (measured for the table B2:E7 that gets a row: C3:C7, C2:C7, B3:E7, $C3:C$7 reach to row 8;
/// C4:C7, C3:C6, C1:C7, C3:F7, A3:E7, B7:E7, 3:7 stay).
/// </summary>
sealed class RowStretch(Worksheet sheet, int column, int lastColumn) : CellEdit(sheet)
{
    /// <summary>The first row of data, the row of the headers (that of the data where there are none) and the last row of data.</summary>
    public required int First, Header, Last;

    /// <summary>The rows the data begin and end in from now on; the headers stay.</summary>
    public required int NewFirst, NewLast;

    /// <summary>Whether formats by condition and validations follow too; else they stay with their cells, and only their formulas follow.</summary>
    public bool Marks { get; init; } = true;

    /// <summary>Whether formats by condition and validations of a single cell follow as those of more do; a reference to a single cell never does.</summary>
    public bool Singles { get; init; }

    /// <summary>The last row formats by condition reach to, where that is not the last one of the data.</summary>
    public int? Conditioned { get; init; }

    /// <summary>The edit that changes nothing, for what else is to be carried through all formulas.</summary>
    public static RowStretch None(Worksheet sheet) => new(sheet, 0, -1) { First = 0, Header = 0, Last = 0, NewFirst = 0, NewLast = 0 };

    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single)
    {
        if (single || !ReferenceEquals(sheet, Sheet) || area.Column < column || area.LastColumn > lastColumn || area.LastRow != Last || area.Row != First && area.Row != Header)
            return Fate.Kept;
        var made = area with { Row = area.Row == First ? NewFirst : area.Row, LastRow = NewLast };
        if (made == area)
            return Fate.Kept;
        area = made;
        return Fate.Moved;
    }

    public override bool Place(ref Worksheet sheet, ref int row, ref int column) => true;

    public override IEnumerable<Worksheet> Sheets => [];
}
