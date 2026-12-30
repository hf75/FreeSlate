using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Formulas;

// References of formulas as tokens: cells and areas, those of other sheets and workbooks, lost ones, names, tables, and
// the tokens that announce joined references with the cells they cover.
sealed partial class TokenWriter
{
    /// <summary>The last row and column of the older format.</summary>
    const int LastRowXls = 65535, LastColumnXls = 255;

    /// <summary>
    /// A cell or an area. Its corners are put in order, each coordinate with its own dollar sign (B$2:A1 is A1:B$2).
    /// .xls cuts whole rows and columns to the ones it has; any other reference beyond them is a lost one there, of
    /// the reference class wherever it stands (measured).
    /// </summary>
    void Reference(RefNode node, int cls)
    {
        var (r1, r1Relative) = Row(node, node.Row1, node.RowAbsolute1, 0);
        var (r2, r2Relative) = Row(node, node.Row2, node.RowAbsolute2, Grid.Rows - 1);
        var (c1, c1Relative) = Column(node, node.Column1, node.ColumnAbsolute1, 0);
        var (c2, c2Relative) = Column(node, node.Column2, node.ColumnAbsolute2, Grid.Columns - 1);
        if (node.Kind == RefKind.Cell)
        {
            // A name names cells of sheets only.
            var sheets = node.Sheet != null ? Sheets(node.Sheet) : place == TokenPlace.Name ? tables.OwnSheet : -1;
            Cell(sheets, r1, c1, r1Relative, c1Relative, cls);
            return;
        }
        if (r1 > r2)
            (r1, r2, r1Relative, r2Relative) = (r2, r1, r2Relative, r1Relative);
        if (c1 > c2)
            (c1, c2, c1Relative, c2Relative) = (c2, c1, c2Relative, c1Relative);
        Area(node.Sheet != null ? Sheets(node.Sheet) : place == TokenPlace.Name ? tables.OwnSheet : -1,
            r1, c1, r2, c2, r1Relative, c1Relative, r2Relative, c2Relative, cls);
    }

    (int Row, bool Relative) Row(RefNode node, int value, bool absolute, int whole) => node.Kind == RefKind.Columns
        ? (whole, false)
        : (Near(RefNode.At(value, absolute, row, Grid.Rows), absolute, Grid.Rows, LastRowXls + 1), !absolute);

    (int Column, bool Relative) Column(RefNode node, int value, bool absolute, int whole) => node.Kind == RefKind.Rows
        ? (whole, false)
        : (Near(RefNode.At(value, absolute, column, Grid.Columns), absolute, Grid.Columns, LastColumnXls + 1), !absolute);

    /// <summary>
    /// A relative coordinate of a name that lies before the first row or column stands at the far end of the grid, in .xls
    /// at the end of the smaller one: $G1048576 becomes $G65536, XFD1 becomes IV1 (measured).
    /// </summary>
    int Near(int at, bool absolute, int all, int older) => xls && place == TokenPlace.Name && !absolute && at >= all - older ? at - (all - older) : at;

    /// <summary>The place of a prefix's sheets in the file's table; the place of lost sheets for ones there are not.</summary>
    int Sheets(SheetPrefix prefix) => tables.Sheets(prefix) is >= 0 and var known ? known : tables.LostSheet;

    void Cell(int sheets, int r, int c, bool rowRelative, bool columnRelative, int cls)
    {
        if (xls && place == TokenPlace.Value && sheets < 0)
            sheets = tables.OwnSheet;
        if (xls && (r > LastRowXls || c > LastColumnXls || place == TokenPlace.Value && (rowRelative || columnRelative)))
        {
            Clipped |= r > LastRowXls || c > LastColumnXls;
            Lost(sheets, 1, area: false);
            return;
        }
        // Distances have tokens of their own where the reference names no sheet; with one the token is the same.
        var apart = distances && sheets < 0 && (rowRelative || columnRelative);
        Class(sheets >= 0 ? 0x3A : apart ? 0x2C : 0x24, cls);
        if (sheets >= 0)
            On(sheets);
        PutRow(r, rowRelative);
        PutColumn(c, rowRelative, columnRelative);
    }

    void Area(int sheets, int r1, int c1, int r2, int c2, bool r1Relative, bool c1Relative, bool r2Relative, bool c2Relative, int cls)
    {
        // Areas down to the last row of .xls are kept as distances in rules and validations there, absolute ones too (measured).
        var apart = distances && sheets < 0 && (r1Relative || c1Relative || r2Relative || c2Relative);
        if (xls)
        {
            if (place == TokenPlace.Value && sheets < 0)
                sheets = tables.OwnSheet;
            if (r1 == 0 && r2 == Grid.Rows - 1)
                r2 = LastRowXls;
            if (c1 == 0 && c2 == Grid.Columns - 1)
                c2 = LastColumnXls;
            if (r2 > LastRowXls || c2 > LastColumnXls || place == TokenPlace.Value && (r1Relative || c1Relative || r2Relative || c2Relative))
            {
                Clipped |= r2 > LastRowXls || c2 > LastColumnXls;
                Lost(sheets, 1, area: true);
                return;
            }
            apart |= sheets < 0 && r2 == LastRowXls && place is TokenPlace.Rule or TokenPlace.Validation or TokenPlace.List;
        }
        Class(sheets >= 0 ? 0x3B : apart ? 0x2D : 0x25, cls);
        if (sheets >= 0)
            On(sheets);
        PutRow(r1, r1Relative);
        PutRow(r2, r2Relative);
        PutColumn(c1, r1Relative, c1Relative);
        PutColumn(c2, r2Relative, c2Relative);
    }

    void PutRow(int value, bool relative)
    {
        if (distances && relative)
            value -= row;
        if (xls)
            Short((ushort)value);
        else
            Long((uint)(value & (Grid.Rows - 1)));
    }

    void PutColumn(int value, bool rowRelative, bool columnRelative)
    {
        if (distances && columnRelative)
            value -= column;
        value &= xls ? LastColumnXls : Grid.Columns - 1;
        Short((ushort)(value | (columnRelative ? 0x4000 : 0) | (rowRelative ? 0x8000 : 0)));
    }

    /// <summary>The place in the table of sheets of what a token names on one of them.</summary>
    void On(int sheets)
    {
        Shareable = false;
        Short((ushort)sheets);
        Tell(sheets, 0);
    }

    /// <summary>In the history of a shared workbook: which sheets or which name a token means, behind the formula.</summary>
    void Tell(int sheets, int name)
    {
        if (tables.Told(sheets, name) is not { } told)
            return;
        if (told.Length == 0)
            throw new Unwritable("a history holds no formula that names another workbook");
        told.CopyTo(ExtraRoom(told.Length));
    }

    /// <summary>The number of a name.</summary>
    void Counted(int sheets, int name)
    {
        Long((uint)name);
        Tell(sheets, name);
    }

    /// <summary>A reference to cells that are gone, on a sheet of the file's table or without one (-1).</summary>
    void Lost(int sheets, int cls, bool area)
    {
        Class(sheets >= 0 ? area ? 0x3D : 0x3C : area ? 0x2B : 0x2A, cls);
        if (sheets >= 0)
            On(sheets);
        Room(area ? xls ? 8 : 12 : xls ? 4 : 6).Clear();
    }

    /// <summary>
    /// #REF! as Excel keeps it: a lost cell of the class the place asks for; in a name one of a lost sheet, in a rule
    /// or a validation one of the own sheet; with a sheet written before it one of that sheet (measured).
    /// </summary>
    void Lost(ErrorNode node, int cls)
    {
        if (xls && place == TokenPlace.Value)
            cls = 1;
        var mark = node.Text.LastIndexOf("#REF!", StringComparison.OrdinalIgnoreCase);
        if (mark > 1 && node.Text[mark - 1] == '!')
        {
            Lost(Sheets(FormulaParser.PrefixOf(node.Text[..(mark - 1)])), cls, area: false);
            return;
        }
        // Cells of a sheet that is gone (#REF!A1) keep their place, which Excel goes on showing.
        if (mark == 0 && node.Text.Length > 5 && FormulaParser.TryParse(node.Text[5..], row, column) is { Root: RefNode { Sheet: null } cells })
        {
            cells.Sheet = gone;
            Reference(cells, cls);
            return;
        }
        Lost(place switch
        {
            TokenPlace.Name => tables.LostSheet,
            TokenPlace.Rule or TokenPlace.Value or TokenPlace.Validation or TokenPlace.List => tables.OwnSheet,
            _ => -1,
        }, cls, area: false);
    }

    /// <summary>What stands before the cells of a sheet that is not there any more.</summary>
    static readonly SheetPrefix gone = new("#REF!", null, "#REF!", null);

    /// <summary>A name: this workbook's by its number, one written with its sheet or another workbook's by the numbers of both.</summary>
    void Name(NameNode node, int cls)
    {
        if (node.Sheet != null)
        {
            var (sheets, index) = tables.Name(node.Sheet, node.Name, called: false);
            External(sheets, index, cls);
            return;
        }
        // A function given as a value (GROUPBY(A1:A9,B1:B9,_xleta.SUM)) is a value wherever it stands, and nothing to .xls.
        if (node.Name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase))
        {
            if (xls)
                throw new Beyond();
            cls = 2;
        }
        // A field or an item in a formula of a pivot table has a token of its own ([MS-XLS] 2.5.198.91 PtgSxName).
        if (place == TokenPlace.Pivot)
        {
            Put(0x18);
            Put(0x1D);
            Long((uint)tables.Name(node.Name, called: false));
            return;
        }
        Class(0x23, cls);
        Counted(-1, tables.Name(node.Name, called: false));
    }

    /// <summary>A name behind an entry of the table of sheets: of a sheet, another workbook or the add-in.</summary>
    void External(int sheets, int name, int cls)
    {
        Class(0x39, cls);
        Shareable = false;
        Short((ushort)sheets);
        Counted(sheets, name);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Tables

    /// <summary>What the token of a reference into a table says of it (PtgList, [MS-XLSB] 2.5.98.66; the bits as Excel writes them).</summary>
    const int AllRows = 0x04, HeaderRows = 0x08, DataRows = 0x10, TotalsRows = 0x20, OwnRow = 0x240, BlanksInside = 0x80, BlanksAfterCommas = 0x100, NoTable = 0x3000;

    /// <summary>
    /// A reference into a table. A column alone, where a plain formula takes one value, is the column's cell in the
    /// formula's row. .xls has no tables: there they are the cells they name, and an error value where they name none.
    /// </summary>
    void TablePart(TableRefNode node, int cls, bool single = false)
    {
        Shareable = false;
        var table = tables.Table(node.Table, row, column);
        var part = table == null ? null : StructuredReference.Parse(node.Table, node.Specifier);
        var (first, last) = (0, 0);
        if (part?.FirstColumn != null)
        {
            first = table!.ColumnIndex(part.FirstColumn);
            last = part.LastColumn == null ? first : table.ColumnIndex(part.LastColumn);
            if (first < 0 || last < 0)
                part = null;
        }
        if (part is { FirstColumn: not null, LastColumn: null, All: false, Headers: false, Data: false, Totals: false, ThisRow: false } && !arrays && cls == 2 && !single)
            part.ThisRow = true;
        if (xls)
        {
            Cells(table, part, cls);
            return;
        }
        Put(0x18);
        Put(0x19);
        if (part == null)
        {
            Short((ushort)(place == TokenPlace.Name ? tables.LostSheet : tables.OwnSheet));
            Short((ushort)(NoTable | (cls - 1) << 10));
            Long(uint.MaxValue);
            Long(0);
            return;
        }
        var flags = (part.FirstColumn == null ? 0 : part.LastColumn == null ? 1 : 2) | (cls - 1) << 10
                    | (part.All ? AllRows : 0) | (part.Headers ? HeaderRows : 0) | (part.Data ? DataRows : 0) | (part.Totals ? TotalsRows : 0) | (part.ThisRow ? OwnRow : 0)
                    | Written(node.Specifier);
        Short((ushort)tables.Sheet(table!.Sheet));
        Short((ushort)flags);
        Long(tables.Number(table));
        Short((ushort)first);
        Short((ushort)last);
    }

    /// <summary>The blanks the token keeps: inside the outer brackets (Table1[ [#All],[A] ]) and after commas.</summary>
    static int Written(string specifier)
    {
        var inner = specifier.AsSpan(1, Math.Max(0, specifier.Length - 2));
        if (!StructuredReference.Opens(inner))
            return 0;
        var flags = inner[0] == ' ' ? BlanksInside : 0;
        for (var i = 0; i + 1 < inner.Length; i++)
        {
            if (inner[i] == '\'')
                i++;
            else if (inner[i] == '[')
            {
                while (i < inner.Length && inner[i] != ']')
                    i += inner[i] == '\'' ? 2 : 1;
            }
            else if (inner[i] == ',' && inner[i + 1] == ' ')
                return flags | BlanksAfterCommas;
        }
        return flags;
    }

    /// <summary>The cells a reference into a table names, for .xls: absolute, on the table's sheet; the formula's own row a relative one.</summary>
    void Cells(Table? table, StructuredReference? part, int cls)
    {
        if (table == null || part == null || part.ThisRow && place == TokenPlace.Name || part.Area(table, row, out var area) != null
            || part.ThisRow && tables.Sheet(table.Sheet) != tables.OwnSheet)
        {
            Put(0x1C);
            Put((byte)CellError.Reference);
            return;
        }
        // A total below a column of its table names the cells above it, as in the lists of Excel 2003: SUBTOTAL(109,Table1[Age])
        // in D11 is SUBTOTAL(109,D2:D10) there (measured).
        if (place == TokenPlace.Cell && table.TotalsRows > 0 && row == table.Range.LastRow && area.Column == column && area.LastColumn == column && area.LastRow < row
            && tables.Sheet(table.Sheet) == tables.OwnSheet)
        {
            if (area.IsSingleCell)
                Cell(-1, area.Row, column, true, true, cls);
            else
                Area(-1, area.Row, column, area.LastRow, column, true, true, true, true, cls);
            return;
        }
        var sheet = tables.Sheet(table.Sheet);
        if (area.IsSingleCell)
            Cell(sheet, area.Row, area.Column, part.ThisRow, false, cls);
        else
            Area(sheet, area.Row, area.Column, area.LastRow, area.LastColumn, part.ThisRow, false, part.ThisRow, false, cls);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Joined references

    /// <summary>What is known of the cells joined references cover before the formula is calculated.</summary>
    enum Covered : byte { Known, Lost, Unknown }

    /// <summary>
    /// The token before references joined by a colon, a blank or a comma, which says how many bytes of tokens make
    /// them, and where the formula's text alone tells, the cells they cover: in the order of the areas, equal ones
    /// twice, each area with each where they intersect, the rectangle around both where a colon joins them (measured).
    /// Gives the place of the length, which is known when they are written.
    /// </summary>
    int Announce(BinaryNode node, int cls, State state, bool keep)
    {
        var areas = new List<RangeRef>();
        var covered = place == TokenPlace.Name ? Covered.Unknown : Cover(node, areas);
        // More areas than a selection can have are left to the calculation.
        if (covered == Covered.Known && areas.Count > (xls ? 8000 : 65535))
            covered = Covered.Unknown;
        if (covered == Covered.Unknown)
            Class(0x29, cls);
        else if (tables.Logged)
        {
            Class(0x28, cls);
            Room(4).Clear();
        }
        else
        {
            // Several areas are no one value; and areas without a cell in common are none.
            CellError? none = covered == Covered.Lost ? CellError.Reference
                : node.Op == BinaryOp.Union && cls != 1 ? CellError.Value
                : areas.Count == 0 ? CellError.Null : null;
            Class(none == null ? 0x26 : 0x27, cls);
            Room(4).Clear();
            if (none is { } error)
                tokens[count - 4] = (byte)error;
            else
                Rectangles(areas);
        }
        Short(0);
        return count - 2;
    }

    void Rectangles(List<RangeRef> areas)
    {
        if (!xls)
        {
            BinaryPrimitives.WriteInt32LittleEndian(ExtraRoom(4), areas.Count);
            foreach (var area in areas)
            {
                var room = ExtraRoom(16);
                BinaryPrimitives.WriteInt32LittleEndian(room, area.Row);
                BinaryPrimitives.WriteInt32LittleEndian(room[4..], area.LastRow);
                BinaryPrimitives.WriteInt32LittleEndian(room[8..], area.Column);
                BinaryPrimitives.WriteInt32LittleEndian(room[12..], area.LastColumn);
            }
            return;
        }
        // Cut to the rows and columns the format has.
        var inside = areas.Count(a => a.Row <= LastRowXls && a.Column <= LastColumnXls);
        BinaryPrimitives.WriteUInt16LittleEndian(ExtraRoom(2), (ushort)inside);
        foreach (var area in areas)
        {
            if (area.Row > LastRowXls || area.Column > LastColumnXls)
                continue;
            var room = ExtraRoom(8);
            BinaryPrimitives.WriteUInt16LittleEndian(room, (ushort)area.Row);
            BinaryPrimitives.WriteUInt16LittleEndian(room[2..], (ushort)Math.Min(area.LastRow, LastRowXls));
            BinaryPrimitives.WriteUInt16LittleEndian(room[4..], (ushort)area.Column);
            BinaryPrimitives.WriteUInt16LittleEndian(room[6..], (ushort)Math.Min(area.LastColumn, LastColumnXls));
        }
    }

    /// <summary>The areas joined references cover, as far as cells of the own sheet are joined; the left side is walked without calling itself.</summary>
    Covered Cover(Node node, List<RangeRef> areas)
    {
        var joins = new Stack<BinaryNode>();
        while (true)
        {
            if (node is ParenNode paren)
                node = paren.Inner;
            else if (node is BinaryNode { Op: BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range } join)
            {
                joins.Push(join);
                node = join.Left;
            }
            else
                break;
        }
        Covered covered;
        switch (node)
        {
            case RefNode { Sheet: null } reference:
                areas.Add(reference.Resolve(row, column));
                covered = Covered.Known;
                break;
            case ErrorNode { Value: CellError.Reference } lost when lost.Text[0] == '#':
                covered = Covered.Lost;
                break;
            default:
                return Covered.Unknown;
        }
        List<RangeRef>? others = null;
        while (joins.TryPop(out var join))
        {
            var right = join.Op == BinaryOp.Union ? areas : others ??= [];
            if (right != areas)
                right.Clear();
            var second = Cover(join.Right, right);
            if (second == Covered.Unknown)
                return Covered.Unknown;
            if (second == Covered.Lost)
                covered = Covered.Lost;
            if (covered == Covered.Lost || join.Op == BinaryOp.Union)
                continue;
            if (join.Op == BinaryOp.Range)
            {
                // An empty side leaves nothing to put a rectangle around.
                if (areas.Count == 0 || right.Count == 0)
                {
                    areas.Clear();
                    continue;
                }
                var around = areas.Concat(right).Aggregate((a, b) => a.Union(b));
                areas.Clear();
                areas.Add(around);
                continue;
            }
            if ((long)areas.Count * right.Count > 65536)
                return Covered.Unknown;
            var common = new List<RangeRef>();
            foreach (var a in areas)
            {
                foreach (var b in right)
                {
                    if (a.Intersect(b) is { } shared)
                        common.Add(shared);
                }
            }
            areas.Clear();
            areas.AddRange(common);
        }
        return covered;
    }
}
