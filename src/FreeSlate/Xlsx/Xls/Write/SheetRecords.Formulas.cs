using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Cells with formulas ([MS-XLS] 2.4.127 Formula with Array, Table, ShrFmla and String behind it).
    sealed partial class SheetRecords
    {
        /// <summary>A formula as a cell of a range has it that belongs to an array formula, a shared one or a data table: its kind, the row and the column of the cell with the formula.</summary>
        const byte Shared = 0x01, Tabled = 0x02;

        /// <summary>The most cells that share a formula: their count has one byte.</summary>
        const int MostSharing = 255;

        /// <summary>What an array formula or a data table fills: every cell of the range has a record, those the sheet does not have, too.</summary>
        sealed class Fill(RangeRef range, FormulaTokens tokens, DataTable? table, bool always)
        {
            public readonly RangeRef Range = range;
            public readonly FormulaTokens Tokens = tokens;
            public readonly DataTable? Table = table;
            public readonly bool Always = always;
        }

        /// <summary>Cells that share a formula: those of the workbook in the order of their records, no more than one record counts.</summary>
        sealed class Share(int row, int column)
        {
            /// <summary>The first cell, whose record the formula follows.</summary>
            public readonly int Row = row, Column = column;
            public int LastRow = row, FirstColumn = column, LastColumn = column, Uses;

            /// <summary>The cells of the last row and the row before it, which a new record takes over where the row does not fit any more.</summary>
            public int RowUses, RowColumn = column, RowBefore = row;

            /// <summary>The cells the next record has, and, in the first, the last record made so far.</summary>
            public Share? Next, Last;

            /// <summary>The tokens; null where each cell has the formula for itself.</summary>
            public byte[]? Tokens;

            /// <summary>What of the formula is lost.</summary>
            public FormulaLoss Losses;

            /// <summary>How many cells are written.</summary>
            public int Written;

            /// <summary>
            /// Whether Excel lets the cells share it (measured with the 490 groups of the test workbooks): the rectangle around
            /// them has six cells or more, and half of these or more use the formula.
            /// </summary>
            public bool Pays => (LastRow - Row + 1) * (LastColumn - FirstColumn + 1) is >= 6 and var cells && 2 * Uses >= cells;
        }

        /// <summary>The ranges filled by arrays and data tables, by their first cells.</summary>
        readonly Dictionary<long, Fill> fills = [];

        /// <summary>Those of more than one cell in the order of their rows, how many of them have begun, and those in the rows at hand.</summary>
        List<Fill> wide = [];
        int begun;
        readonly List<Fill> active = [];

        readonly Dictionary<Formula, Share> shares = [];

        /// <summary>Reads what fills ranges of the sheet. An array the format cannot hold stays as the values it gives.</summary>
        void Filled()
        {
            foreach (var (key, array) in sheet.Arrays)
            {
                var (row, column) = Grid.Cell(key);
                if (Within(array.Range) != array.Range)
                    Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, array.Range);
                else if (sheet.Cells.Row(row) is { } cells && cells.Find(column) is >= 0 and var at && cells.Cells[at].Formula is { } formula)
                {
                    if (FormulaText.Parts(formula) is { } parts && owner.Encode(parts, TokenPlace.Array, Index, row, column) is { } tokens)
                    {
                        fills[key] = new Fill(array.Range, tokens, null, array.Always || (cells.Cells[at].Flags & CellFlags.Always) != 0);
                        if (array.Dynamic)
                            Lost(CompatibilityProblem.SpillingFormulas, CompatibilityLoss.Content, array.Range);
                    }
                    else
                        Lost(CompatibilityProblem.Formulas, CompatibilityLoss.Content, array.Range);
                }
            }
            foreach (var (key, table) in sheet.DataTables)
            {
                if (Within(table.Range) != table.Range)
                    Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, table.Range);
                else
                    fills[key] = new Fill(table.Range, new FormulaTokens([], []), table, table.Always);
            }
            wide = [.. fills.Values.Where(f => !f.Range.IsSingleCell).OrderBy(f => f.Range.Row)];
        }

        /// <summary>Finds the cells that share a formula.</summary>
        void Sharing(in RangeRef used)
        {
            for (var r = used.Row; r <= used.LastRow; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    if (cell.Column >= BookWriter.Columns)
                        break;
                    if (cell.Formula is { } formula && (cell.Flags & (CellFlags.ArrayAnchor | CellFlags.TableAnchor)) == 0)
                        Use(formula, r, cell.Column);
                }
            }

            void Use(Formula formula, int r, int c)
            {
                ref var first = ref CollectionsMarshal.GetValueRefOrAddDefault(shares, formula, out _);
                first ??= new Share(r, c);
                var share = first.Last ?? first;
                if (share.Uses == MostSharing)
                {
                    // The next record begins with a whole row where the row did not begin this one.
                    var whole = r == share.LastRow && share.Row != r;
                    var next = whole ? new Share(r, share.RowColumn) { Uses = share.RowUses, LastColumn = share.LastColumn } : new Share(r, c);
                    if (whole)
                        (share.Uses, share.LastRow) = (share.Uses - share.RowUses, share.RowBefore);
                    share.Next = first.Last = next;
                    share = next;
                    share.RowUses = share.Uses;
                }
                if (r != share.LastRow)
                    (share.RowBefore, share.LastRow, share.RowUses, share.RowColumn) = (share.LastRow, r, 0, c);
                share.Uses++;
                share.RowUses++;
                share.FirstColumn = Math.Min(share.FirstColumn, c);
                share.LastColumn = Math.Max(share.LastColumn, c);
            }
        }

        /// <summary>The ranges in the rows from one to another.</summary>
        void Activate(int first, int last)
        {
            active.RemoveAll(f => f.Range.LastRow < first);
            for (; begun < wide.Count && wide[begun].Range.Row <= last; begun++)
                active.Add(wide[begun]);
        }

        /// <summary>A row with all the cells the ranges in it have; null where there is nothing.</summary>
        Row? RowAt(int r)
        {
            var row = sheet.Cells.Row(r);
            OwnRow? made = null;
            foreach (var fill in active)
            {
                if (r < fill.Range.Row || r > fill.Range.LastRow)
                    continue;
                for (var c = fill.Range.Column; c <= fill.Range.LastColumn; c++)
                {
                    if ((made ?? row)?.Find(c) >= 0)
                        continue;
                    if (made == null)
                    {
                        made = new OwnRow();
                        if (row != null)
                            made.Exchange(new OwnRow.Content([.. row.Cells], row.Height, row.Descent, row.Style, row.Flags, row.OutlineLevel));
                    }
                    ref var cell = ref made.Ensure(c);
                    cell.Style = (made.Flags & RowFlags.CustomFormat) != 0 ? made.Style : Given[c];
                    cell.Flags = CellFlags.ArrayPart;
                }
            }
            return made ?? row;
        }

        /// <summary>Writes a cell with a formula or one a formula elsewhere fills; false where the cell is written as the value it shows.</summary>
        bool FormulaCell(int r, in Cell cell)
        {
            Fill? fill = null;
            if ((cell.Flags & (CellFlags.ArrayAnchor | CellFlags.TableAnchor)) == 0 || !fills.TryGetValue(Grid.Key(r, cell.Column), out fill))
            {
                foreach (var one in active)
                {
                    if (one.Range.Contains(r, cell.Column))
                        fill = one;
                }
            }
            if (fill != null)
            {
                var first = fill.Range.Row == r && fill.Range.Column == cell.Column;
                Belongs(r, in cell, fill.Table == null ? Shared : Tabled, fill.Range.Row, fill.Range.Column, first && fill.Always && fill.Table == null ? 1 : 0);
                if (first)
                    Filling(fill);
                Said(in cell);
                return true;
            }
            if (cell.Formula is not { } formula)
                return false;
            if (shares.TryGetValue(formula, out var share))
            {
                if (share.Written++ == 0)
                    share.Tokens = share.Pays ? SharedTokens(formula, share) : null;
                if (share.Written == share.Uses && share.Next != null)
                    shares[formula] = share.Next;
                if (share.Tokens is { } tokens)
                {
                    Belongs(r, in cell, Shared, share.Row, share.Column, 8);
                    if (share.Written == 1)
                        Output.Begin(Rt.ShrFmla).U16(share.Row).U16(share.LastRow).U8(share.FirstColumn).U8(share.LastColumn).U8(0).U8(share.Uses).U16(tokens.Length).Bytes(tokens).End();
                    Said(in cell);
                    if (owner.report != null)
                        owner.Lost(share.Losses, sheet, new RangeRef(new CellRef(r, cell.Column)));
                    return true;
                }
            }
            if (FormulaText.Parts(formula) is not { } parts || !owner.Write(parts, TokenPlace.Cell, Index, r, cell.Column))
            {
                Lost(CompatibilityProblem.Formulas, CompatibilityLoss.Content, new RangeRef(new CellRef(r, cell.Column)));
                return false;
            }
            if (owner.report != null)
                owner.Lost(owner.Losses(parts), sheet, new RangeRef(new CellRef(r, cell.Column)));
            Head(r, in cell, 0);
            Output.U16(owner.tokens.Tokens.Length).Bytes(owner.tokens.Tokens).Bytes(owner.tokens.Extra).End();
            Said(in cell);
            return true;
        }

        /// <summary>The tokens cells can share; null where they cannot: relative references are kept as distances, which lead round the edge of the sheet.</summary>
        byte[]? SharedTokens(Formula formula, Share share)
        {
            if (FormulaText.Parts(formula) is not { } parts)
                return null;
            foreach (var node in Nodes(parts.Root))
            {
                if (node is not RefNode reference)
                    continue;
                bool Fits(int value, bool absolute, int from, int to, int all, int most)
                {
                    var (first, last) = (RefNode.At(value, absolute, from, all), RefNode.At(value, absolute, to, all));
                    return first < most && last < most && first <= last;
                }
                bool Rows(int value, bool absolute) => reference.Kind == RefKind.Columns || Fits(value, absolute, share.Row, share.LastRow, Grid.Rows, BookWriter.Rows);
                bool Columns(int value, bool absolute) => reference.Kind == RefKind.Rows || Fits(value, absolute, share.FirstColumn, share.LastColumn, Grid.Columns, BookWriter.Columns);
                if (!Rows(reference.Row1, reference.RowAbsolute1) || !Columns(reference.Column1, reference.ColumnAbsolute1)
                    || reference.Kind != RefKind.Cell && (!Rows(reference.Row2, reference.RowAbsolute2) || !Columns(reference.Column2, reference.ColumnAbsolute2)))
                    return null;
            }
            if (!owner.Write(parts, TokenPlace.Shared, Index, share.Row, share.Column) || owner.tokens is not { Shareable: true, Replaced: false, Extra.Length: 0 })
                return null;
            share.Losses = owner.Losses(parts);
            return owner.tokens.Tokens.ToArray();
        }

        /// <summary>All parts of a formula.</summary>
        public static IEnumerable<Node> Nodes(Node root)
        {
            var stack = new Stack<Node>();
            stack.Push(root);
            while (stack.TryPop(out var node))
            {
                yield return node;
                switch (node)
                {
                    case FunctionNode function:
                        foreach (var argument in function.Arguments)
                            stack.Push(argument);
                        break;
                    case CallNode call:
                        stack.Push(call.Target);
                        foreach (var argument in call.Arguments)
                            stack.Push(argument);
                        break;
                    case BinaryNode binary:
                        stack.Push(binary.Left);
                        stack.Push(binary.Right);
                        break;
                    case UnaryNode unary:
                        stack.Push(unary.Operand);
                        break;
                    case PostfixNode postfix:
                        stack.Push(postfix.Operand);
                        break;
                    case ParenNode paren:
                        stack.Push(paren.Inner);
                        break;
                }
            }
        }

        /// <summary>
        /// The beginning of a formula's record: the cell, the value it had ([MS-XLS] 2.5.133: a number, or a kind of value in
        /// its place) and whether it is calculated when the file is opened: where the workbook says so, and where its value is
        /// not known. For data tables their own record says it (measured).
        /// </summary>
        void Head(int r, in Cell cell, int flags, bool table = false)
        {
            Output.Begin(Rt.Formula).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style));
            switch (cell.Kind)
            {
                case ValueKind.Number:
                    Output.F64(cell.Number);
                    break;
                case ValueKind.Text:
                    Output.U8(Said(cell.TextItem).Length == 0 ? 3 : 0).Zeros(5).U16(0xFFFF);
                    break;
                case ValueKind.Logical:
                    Output.U8(1).U8(0).U8(cell.Number != 0 ? 1 : 0).Zeros(3).U16(0xFFFF);
                    break;
                case ValueKind.Error:
                    Output.U8(2).U8(0).U8(LinkTable.BoolErr((CellError)(byte)cell.Number)).Zeros(3).U16(0xFFFF);
                    break;
                default:
                    Output.U8(3).Zeros(5).U16(0xFFFF);
                    break;
            }
            Output.U16(flags | (!table && ((cell.Flags & (CellFlags.Always | CellFlags.Dirty)) != 0 || cell.HasFormula && cell.Kind == ValueKind.Empty) ? 1 : 0)).U32(0);
        }

        /// <summary>The record of a cell whose formula stands behind the record of another one, or its own.</summary>
        void Belongs(int r, in Cell cell, byte kind, int row, int column, int flags)
        {
            Head(r, in cell, flags, kind == Tabled);
            Output.U16(5).U8(kind).U16(row).U16(column).End();
        }

        /// <summary>The array formula or the data table behind the record of its first cell.</summary>
        void Filling(Fill fill)
        {
            var range = fill.Range;
            Output.Begin(fill.Table == null ? Rt.Array : Rt.Table).U16(range.Row).U16(range.LastRow).U8(range.Column).U8(range.LastColumn);
            if (fill.Table is not { } table)
            {
                Output.U16(fill.Always ? 1 : 0).U32(0).U16(fill.Tokens.Parsed.Length).Bytes(fill.Tokens.Parsed).Bytes(fill.Tokens.Extra).End();
                return;
            }
            // The cells the values of the first row and the first column are put into; -1 for one that is no more.
            var first = !table.Deleted1 && CellRef.TryParse(table.Input1 ?? "", out var one) && one is { Row: < BookWriter.Rows, Column: < BookWriter.Columns } ? one : (CellRef?)null;
            var second = table.TwoDimensional && !table.Deleted2 && CellRef.TryParse(table.Input2 ?? "", out var two) && two is { Row: < BookWriter.Rows, Column: < BookWriter.Columns } ? two : (CellRef?)null;
            Output.U16((table.Always ? 1 : 0) | (table.RowInput ? 4 : 0) | (table.TwoDimensional ? 8 : 0) | (first == null ? 0x10 : 0) | (table.TwoDimensional && second == null ? 0x20 : 0));
            Output.U16(first?.Row ?? -1).U16(first?.Column ?? -1).U16(second?.Row ?? -1).U16(second?.Column ?? (table.TwoDimensional ? -1 : 0)).End();
        }

        static string Said(object? item) => item as string ?? item?.ToString() ?? "";

        /// <summary>
        /// The text a formula gives, behind its record. One too long for a record goes on in others, each of which says again
        /// how its characters are stored (measured: 8,220 bytes in each).
        /// </summary>
        void Said(in Cell cell)
        {
            const int Most = 8220;
            if (cell.Kind != ValueKind.Text || Cut(Said(cell.TextItem), 32_767) is not { Length: > 0 } text)
                return;
            var wide = !BiffWriter.IsNarrow(text);
            var (at, room) = (0, Most - 3);
            Output.Begin(Rt.String).U16(text.Length);
            while (true)
            {
                var take = Math.Min(text.Length - at, wide ? room / 2 : room);
                Output.U8(wide ? 1 : 0).Characters(text.AsSpan(at, take), wide);
                at += take;
                if (at == text.Length)
                    break;
                Output.Next();
                room = Most - 1;
            }
            Output.End();
        }
    }
}
