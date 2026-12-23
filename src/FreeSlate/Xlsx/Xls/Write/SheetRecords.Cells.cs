using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Columns, rows and cells.
    sealed partial class SheetRecords
    {
        /// <summary>How many rows a block has: their cells stand together, with where each row's begin behind them.</summary>
        const int Block = 32;

        /// <summary>The place of the first of the numbers in the Index record that say where the blocks end.</summary>
        int blocks;

        ColumnList? columns;

        ColumnList Columned => columns ??= ColumnList.Read(sheet);

        /// <summary>The rectangle around the cells and rows the sheet has and the format holds; null for none.</summary>
        RangeRef? Used() => sheet.HasCells && sheet.Cells.Bounds() is { } bounds ? Within(bounds) : null;

        /// <summary>
        /// Leaves room for the record that says where the blocks of rows end; gives the place in it for where the widths of the
        /// columns stand.
        /// </summary>
        int IndexRecord(in RangeRef? bounds)
        {
            Output.Begin(Rt.Index).I32(0).I32(bounds?.Row ?? 0).I32(bounds?.LastRow + 1 ?? 0);
            var widths = Output.Length;
            Output.I32(0);
            blocks = Output.Length;
            if (bounds is { } used)
                Output.Zeros(4 * ((used.LastRow - used.Row) / Block + 1));
            // More than 2,052 blocks do not fit into the record; no sheet of the format has more than 2,048.
            Output.End();
            return widths;
        }

        void Place(int at, int place)
        {
            Output.PutI32(at, place);
            placed.Add(at);
        }

        void Columns(int widths)
        {
            Place(widths, Output.Length);
            Output.Record(Rt.DefColWidth, sheet.Workbook.Culture.Words.ColumnDigits);
            for (var i = 0; i < Columned.Runs.Count; i++)
            {
                var (first, last, look) = Columned.Runs[i];
                if (first >= BookWriter.Columns)
                    continue;
                // Neighbours that are alike stand together.
                while (i + 1 < Columned.Runs.Count && Columned.Runs[i + 1] is var next && next.First == last + 1 && next.Look == look)
                {
                    last = next.Last;
                    i++;
                }
                // Columns that go on beyond those of the format go, in it, past its own last one.
                var end = Math.Min(last, BookWriter.Columns);
                var width = (int)Math.Clamp(Math.Round((look.Width ?? sheet.DefaultWidth) * 256), 0, 0xFF00);
                Output.Begin(Rt.ColInfo).U16(first).U16(end).U16(width).U16(owner.styles.Cell(look.Style));
                Output.U16((look.Hidden ? 1 : 0) | (look.Custom ? 2 : 0) | (look.BestFit ? 4 : 0) | (look.Phonetic ? 8 : 0) | (look.Level & 7) << 8 | (look.Collapsed ? 0x1000 : 0));
                Output.U16(0).End();
            }
        }

        /// <summary>
        /// The width of columns nothing is said of, in 256ths of a digit, where it is not the one Excel gives a new sheet in the
        /// program's language: a German one has room for ten digits, those of a sheet that says nothing eight (measured).
        /// </summary>
        void StandardWidth()
        {
            if (Section("sheetFormatPr") is { } format && (Number(format, "defaultColWidth") != null || (Whole(format, "baseColWidth", 0, 255) ?? 8) != sheet.Workbook.Culture.Words.ColumnDigits))
                Output.Record(Rt.DxGCol, (int)Math.Clamp(Math.Round(sheet.DefaultWidth * 256), 0, 0xFF00));
        }

        /// <summary>A height in the twentieths of a point the format counts in, no more than the 409.5 points a row can have.</summary>
        static int Twips(double points) => (int)Math.Clamp(Math.Round(points * 20), 0, 8190);

        void Cells(in RangeRef? bounds)
        {
            if (bounds is not { } used)
                return;
            Filled();
            Sharing(used);
            var fitting = new Fitting(sheet);
            var standard = Twips(Number(Section("sheetFormatPr"), "defaultRowHeight") ?? 15);
            var fixedHeight = Flag(Section("sheetFormatPr"), "customHeight");
            Span<int> starts = stackalloc int[Block];
            for (var block = used.Row; block <= used.LastRow; block += Block)
            {
                var end = Math.Min(block + Block - 1, used.LastRow);
                var first = -1;
                Activate(block, end);
                for (var r = block; r <= end; r++)
                {
                    if (RowAt(r) is not { } row)
                        continue;
                    if (first < 0)
                        first = Output.Length;
                    // Rows nothing is said of have the height the sheet gives them for good, where it does (measured).
                    RowRecord(r, row, double.IsNaN(row.Height) ? fixedHeight ? standard : Twips(fitting.Row(r) * 0.75) : Twips(row.Height));
                }
                var count = 0;
                for (var r = block; r <= end; r++)
                {
                    if (RowAt(r) is not { } row)
                        continue;
                    starts[count++] = Output.Length;
                    CellsOf(r, row);
                }
                Place(blocks + 4 * ((block - used.Row) / Block), Output.Length);
                var here = Output.Length;
                Output.Begin(Rt.DbCell).I32(first < 0 ? 0 : here - first);
                // The first row's cells count from behind the first row's record, those of each other row from those of the row before.
                for (var i = 0; i < count; i++)
                    Output.U16((int)Math.Min(0xFFFF, i == 0 ? starts[0] - (first + 20) : starts[i] - starts[i - 1]));
                Output.End();
            }
        }

        void RowRecord(int r, Row row, int height)
        {
            var cells = row.Cells;
            var last = cells.Length;
            while (last > 0 && cells[last - 1].Column >= BookWriter.Columns)
                last--;
            var flags = row.Flags;
            bool Has(RowFlags flag) => (flags & flag) != 0;
            Output.Begin(Rt.Row).U16(r).U16(last > 0 ? cells[0].Column : 0).U16(last > 0 ? cells[last - 1].Column + 1 : 0).U16(height).U32(0);
            Output.U16((row.OutlineLevel & 7) | (Has(RowFlags.Collapsed) ? 0x10 : 0) | (Has(RowFlags.Hidden) ? 0x20 : 0) | (Has(RowFlags.CustomHeight) ? 0x40 : 0)
                | (Has(RowFlags.CustomFormat) ? 0x80 : 0) | 0x100);
            Output.U16((Has(RowFlags.CustomFormat) ? owner.styles.Cell(row.Style) & 0xFFF : StyleTable.Default) | (Has(RowFlags.ThickTop) ? 0x1000 : 0)
                | (Has(RowFlags.ThickBottom) ? 0x2000 : 0) | (Has(RowFlags.Phonetic) ? 0x4000 : 0)).End();
        }

        /// <summary>A number as one of the four bytes most numbers fit into ([MS-XLS] 2.5.217 RkNumber): a whole number or the upper half of a number, as it is or a hundred times it.</summary>
        static bool Rk(double number, out uint rk)
        {
            static bool Plain(double value, out uint rk)
            {
                var bits = BitConverter.DoubleToUInt64Bits(value);
                if ((bits & 0x3_FFFF_FFFF) == 0)
                {
                    rk = (uint)(bits >> 32);
                    return true;
                }
                if (value is >= -536_870_912 and <= 536_870_911 && value == Math.Truncate(value))
                {
                    rk = (uint)((int)value << 2) | 2;
                    return true;
                }
                rk = 0;
                return false;
            }
            if (Plain(number, out rk))
                return true;
            var hundredfold = number * 100;
            if (double.IsFinite(hundredfold) && Plain(hundredfold, out rk))
            {
                rk |= 1;
                // Only where dividing gives the number back is it the same number.
                double value = (rk & 2) != 0 ? (int)rk >> 2 : BitConverter.UInt64BitsToDouble((ulong)(rk & 0xFFFFFFFC) << 32);
                return value / 100 == number;
            }
            return false;
        }

        /// <summary>The formats the columns give cells that have none.</summary>
        int[]? given;

        int[] Given
        {
            get
            {
                if (given == null)
                {
                    given = new int[BookWriter.Columns];
                    foreach (var (first, last, look) in Columned.Runs)
                    {
                        for (var c = first; c <= last && c < given.Length; c++)
                            given[c] = look.Style;
                    }
                }
                return given;
            }
        }

        void CellsOf(int r, Row row)
        {
            var cells = row.Cells;
            // An empty cell that looks as a missing one there would is none (Excel leaves it out, too).
            bool Nothing(in Cell cell) => cell.Kind == ValueKind.Empty && owner.styles.Cell(cell.Style) == owner.styles.Cell((row.Flags & RowFlags.CustomFormat) != 0 ? row.Style : Given[cell.Column])
                && !cell.HasFormula && (cell.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) == 0;
            for (var i = 0; i < cells.Length && cells[i].Column < BookWriter.Columns; i++)
            {
                ref readonly var cell = ref cells[i];
                if (cell.HasFormula || (cell.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) != 0)
                {
                    if (FormulaCell(r, in cell))
                        continue;
                }
                if (Nothing(in cell))
                    continue;
                switch (cell.Kind)
                {
                    case ValueKind.Empty:
                        {
                            var end = i + 1;
                            while (end < cells.Length && cells[end].Column == cells[end - 1].Column + 1 && cells[end].Column < BookWriter.Columns
                                   && cells[end] is { Kind: ValueKind.Empty, HasFormula: false } next && (next.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) == 0 && !Nothing(in next))
                                end++;
                            if (end == i + 1)
                                Output.Begin(Rt.Blank).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style)).End();
                            else
                            {
                                Output.Begin(Rt.MulBlank).U16(r).U16(cell.Column);
                                for (var k = i; k < end; k++)
                                    Output.U16(owner.styles.Cell(cells[k].Style));
                                Output.U16(cells[end - 1].Column).End();
                                i = end - 1;
                            }
                            break;
                        }
                    case ValueKind.Number:
                        {
                            if (!Rk(cell.Number, out var rk))
                            {
                                Output.Begin(Rt.Number).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style)).F64(cell.Number).End();
                                break;
                            }
                            var end = i + 1;
                            while (end < cells.Length && cells[end].Column == cells[end - 1].Column + 1 && cells[end].Column < BookWriter.Columns
                                   && cells[end] is { Kind: ValueKind.Number, HasFormula: false } next && (next.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) == 0
                                   && Rk(next.Number, out _))
                                end++;
                            if (end == i + 1)
                                Output.Begin(Rt.Rk).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style)).U32(rk).End();
                            else
                            {
                                Output.Begin(Rt.MulRk).U16(r).U16(cell.Column);
                                for (var k = i; k < end; k++)
                                {
                                    Rk(cells[k].Number, out rk);
                                    Output.U16(owner.styles.Cell(cells[k].Style)).U32(rk);
                                }
                                Output.U16(cells[end - 1].Column).End();
                                i = end - 1;
                            }
                            break;
                        }
                    case ValueKind.Text:
                        Output.Begin(Rt.LabelSst).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style))
                            .I32(owner.strings.Place(cell.TextItem!, sheet.Workbook.Styles.CellFormat(cell.Style).Font)).End();
                        break;
                    case ValueKind.Logical:
                        Output.Begin(Rt.BoolErr).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style)).U8(cell.Number != 0 ? 1 : 0).U8(0).End();
                        break;
                    case ValueKind.Error:
                        Output.Begin(Rt.BoolErr).U16(r).U16(cell.Column).U16(owner.styles.Cell(cell.Style)).U8(LinkTable.BoolErr((CellError)(byte)cell.Number)).U8(1).End();
                        break;
                }
            }
        }

        void Merged()
        {
            const int Most = 1026;
            var ranges = Children(Section("mergeCells"), "mergeCell").Select(e => RangeRef.TryParse(Text(e, "ref") ?? "", out var range) ? Within(range) : null)
                .Where(r => r is { IsSingleCell: false }).Select(r => r!.Value).ToList();
            for (var i = 0; i < ranges.Count; i += Most)
            {
                var count = Math.Min(Most, ranges.Count - i);
                Output.Begin(Rt.MergeCells).U16(count);
                foreach (var range in ranges.GetRange(i, count))
                    Ref8(range);
                Output.End();
            }
        }

        /// <summary>A range as two rows and two columns of two bytes each.</summary>
        void Ref8(in RangeRef range) => Ref8(Output, range);

        static void Ref8(BiffWriter output, in RangeRef range) => output.U16(range.Row).U16(range.LastRow).U16(range.Column).U16(range.LastColumn);

        /// <summary>Ranges as the format writes them after each other: their count, then each. Those beyond the format's sheets are cut or left out.</summary>
        static List<RangeRef> Ranges(string? text)
        {
            var ranges = new List<RangeRef>();
            foreach (var one in (text ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (RangeRef.TryParse(one, out var range) && Within(range) is { } within)
                    ranges.Add(within);
            }
            return ranges;
        }
    }
}
