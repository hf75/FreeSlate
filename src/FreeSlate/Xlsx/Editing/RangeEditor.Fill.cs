using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

// Fills cells from others beside them, as Excel's fill handle, its Fill Down and its dialog Series do.
static partial class RangeEditor
{
    /// <summary>
    /// Fills the cells of a target around a source from it: the source is repeated over them, its runs of numbers, dates
    /// and counted texts going on (see <see cref="FillLine"/>), formulas written for their new cells. Formats go along,
    /// with merged cells, hyperlinks, sparklines and validations; formats by condition and validations of the source
    /// reach over the cells filled (measured: a rule of A3:A4 filled down to A10 is one of A3:A10). Notes stay.
    /// </summary>
    public static void Fill(Worksheet sheet, RangeRef source, RangeRef target, FillKind kind)
    {
        var down = target.Rows != source.Rows;
        if (!target.Contains(source) || target == source || down && target.Columns != source.Columns)
            throw new ArgumentException("The range to fill holds the source and goes on from it in one direction.", nameof(target));
        var onwards = down ? target.Row == source.Row : target.Column == source.Column;
        if (!onwards && (down ? target.LastRow != source.LastRow : target.LastColumn != source.LastColumn))
            throw new ArgumentException("The range to fill holds the source and goes on from it in one direction.", nameof(target));
        var placed = (down, onwards) switch
        {
            (true, true) => target with { Row = source.LastRow + 1 },
            (true, false) => target with { LastRow = source.Row - 1 },
            (false, true) => target with { Column = source.LastColumn + 1 },
            _ => target with { LastColumn = source.Column - 1 },
        };
        Fill(sheet, source, placed, down, kind);
    }

    /// <summary>Copies the first line of a range (the last for a fill up or left) over its others; a range of one line takes the line before it.</summary>
    public static void FillLines(Worksheet sheet, RangeRef range, bool down, bool onwards)
    {
        var source = (down, onwards) switch
        {
            (true, true) => range with { LastRow = range.Row },
            (true, false) => range with { Row = range.LastRow },
            (false, true) => range with { LastColumn = range.Column },
            _ => range with { Column = range.LastColumn },
        };
        var placed = range;
        if (source == range)
        {
            var before = onwards ? -1 : 1;
            source = down ? new RangeRef(range.Row + before, range.Column, range.Row + before, range.LastColumn) : new RangeRef(range.Row, range.Column + before, range.LastRow, range.Column + before);
            if (source.Row < 0 || source.Column < 0 || source.LastRow >= Grid.Rows || source.LastColumn >= Grid.Columns)
                throw new InvalidOperationException("There are no cells before the range to fill it from.");
        }
        else
        {
            placed = (down, onwards) switch
            {
                (true, true) => range with { Row = range.Row + 1 },
                (true, false) => range with { LastRow = range.LastRow - 1 },
                (false, true) => range with { Column = range.Column + 1 },
                _ => range with { LastColumn = range.LastColumn - 1 },
            };
        }
        Fill(sheet, source, placed, down, FillKind.Copy);
    }

    static void Fill(Worksheet sheet, RangeRef source, RangeRef placed, bool down, FillKind kind)
    {
        var book = sheet.Workbook;
        Ready(sheet);
        Locked(sheet, placed);
        Refuse(sheet, placed, merges: true, contents: kind != FillKind.Formats);
        var count = down ? source.Rows : source.Columns;
        var length = down ? placed.Rows : placed.Columns;
        var merges = Merges(sheet);
        var own = merges.Where(source.Intersects).ToList();
        // Merged cells come whole or not at all, over cells merged as they are or not merged (measured).
        if (own.Count > 0 && (own.Any(m => !source.Contains(m)) || length % count != 0) || merges.Any(m => placed.Intersects(m) && !own.Any(o => Repeats(o, m, down, count))))
            throw new InvalidOperationException(Refusals.MergedSizes);
        if (kind != FillKind.Formats && length % count != 0 && sheet.Arrays.Values.Any(a => !a.Dynamic && !a.Range.IsSingleCell && source.Intersects(a.Range)))
            throw new InvalidOperationException(Refusals.Array);

        var (contents, formats) = (kind != FillKind.Formats, kind != FillKind.Values);
        var lines = contents ? Lines(sheet, source, down, kind) : [];
        var links = contents ? Links(sheet, source) : [];
        var sparklines = contents ? RangeSparklines.Of(sheet, source) : [];

        // What the cells filled had goes; what the source has of rules reaches over them.
        Overwrite(sheet, placed, !contents ? CellClear.Formats : formats ? CellClear.All : CellClear.Contents, erase: contents && formats, notes: false);
        var kinds = (formats ? SheetMarkup.Kinds.Conditions : 0) | (contents ? SheetMarkup.Kinds.Validations : 0);
        if (contents && !formats && !book.Refuses)
        {
            var edit = new Overwrite(sheet, placed);
            SheetMarkup.Rewrite(sheet, edit, new ReferenceRewriter(book, edit), SheetMarkup.Kinds.Validations);
        }
        SheetMarkup.Extend(sheet, source, placed, down, kinds);

        var relocation = new Relocation();
        var made = new Dictionary<(Formula, string), Formula>();
        var (newMerges, newLinks) = (new List<RangeRef>(), new List<Link>());
        var carried = formats && length % count == 0 && Looks.For(placed);
        if (carried)
            new Looks(sheet, source).Put(sheet, placed);
        // The source comes again and again, onwards from the cells after it or backwards from those before it; the last time in part.
        var onwards = down ? placed.Row > source.Row : placed.Column > source.Column;
        for (var block = 1; (block - 1) * (long)count < length; block++)
        {
            var by = (onwards ? block : -block) * count;
            var (rows, columns) = down ? (by, 0) : (0, by);
            var part = down
                ? source with { Row = Math.Max(source.Row, placed.Row - by), LastRow = Math.Min(source.LastRow, placed.LastRow - by) }
                : source with { Column = Math.Max(source.Column, placed.Column - by), LastColumn = Math.Min(source.LastColumn, placed.LastColumn - by) };
            var there = Offset(part, rows, columns);
            if (contents)
            {
                var cells = Copies(sheet, part, new Mapping(rows, columns, relocation), made);
                foreach (var cell in cells)
                {
                    var (r, c) = (cell.Row - rows, cell.Column - columns);
                    var value = down ? lines[c - source.Column]?.At(r - source.Row, onwards ? block : -block) : lines[r - source.Row]?.At(c - source.Column, onwards ? block : -block);
                    if (value is double number)
                        (cell.Cell.Kind, cell.Cell.Number, cell.Cell.Item) = (ValueKind.Number, number, null);
                    else if (value is string text)
                        (cell.Cell.Kind, cell.Cell.Number, cell.Cell.Item) = (ValueKind.Text, 0, text);
                }
                if (formats)
                    Put(sheet, cells, carried ? [] : Formats(sheet, part, sheet, there, cells));
                else
                    PutContents(sheet, cells);
                newLinks.AddRange(links.Where(l => l.Range.Intersects(part)).Select(l => l with { Range = Offset(l.Range.Intersect(part)!.Value, rows, columns) }));
                if (sparklines.Where(s => part.Contains(s.Cell.Row, s.Cell.Column)).ToList() is { Count: > 0 } drawn)
                    RangeSparklines.Copy(sheet, sheet, drawn, [(rows, columns)], filled: true);
            }
            else if (!carried)
                PutFormats(sheet, part, sheet, (r, c) => new CellRef(r + rows, c + columns));
            else if (own.Count == 0)
                break;
            if (formats)
                newMerges.AddRange(own.Where(part.Contains).Select(m => Offset(m, rows, columns)));
        }
        AddMerges(sheet, newMerges);
        AddLinks(sheet, sheet, newLinks, 0, 0);
        if (contents)
        {
            TableEditor.Grow(sheet, source.Union(placed), right: true);
            RangeTables.Settle(book, null, (sheet, placed), []);
            book.ReadLinked(sheet, placed);
        }
        sheet.Round(placed);
        Done(book, [sheet]);
    }

    /// <summary>Whether a merged range is where one of the source's comes again.</summary>
    static bool Repeats(RangeRef own, RangeRef merged, bool down, int count) => own.Rows == merged.Rows && own.Columns == merged.Columns
        && (down ? own.Column == merged.Column && (merged.Row - own.Row) % count == 0 : own.Row == merged.Row && (merged.Column - own.Column) % count == 0);

    /// <summary>How each line of the source goes on; null for one that is repeated.</summary>
    static FillLine?[] Lines(Worksheet sheet, RangeRef source, bool down, FillKind kind)
    {
        var lines = new FillLine?[down ? source.Columns : source.Rows];
        // Nothing goes on where only cells of whole rows and columns are blank.
        var used = sheet.Cells.Bounds();
        var filled = used == null ? 0 : Math.Clamp((down ? used.Value.LastColumn - source.Column : used.Value.LastRow - source.Row) + 1, 0, lines.Length);
        // Numbers alone in their lines are copied where the source has nothing else, and go on beside a text, a formula or a blank cell (measured: 5 beside Item 1
        // goes on as 6 beside Item 2, 5 beside 7 stays).
        var alone = (down ? source.Rows : source.Columns) == 1 && filled == lines.Length
            && Enumerable.Range(0, filled).All(i => (down ? Item(sheet, source.Row, source.Column + i) : Item(sheet, source.Row + i, source.Column)).Kind == FillLine.ItemKind.Number);
        for (var i = 0; i < filled; i++)
        {
            var items = new FillLine.Item[down ? source.Rows : source.Columns];
            for (var k = 0; k < items.Length; k++)
                items[k] = down ? Item(sheet, source.Row + k, source.Column + i) : Item(sheet, source.Row + i, source.Column + k);
            var line = FillLine.Of(items, kind, sheet.Workbook, alone);
            lines[i] = line.Any ? line : null;
        }
        return lines;
    }

    internal static FillLine.Item Item(Worksheet sheet, int row, int column)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell))
            return default;
        // A value with fields or a format of its own comes again and starts no series (measured with a number that has a field).
        if (cell.Formula != null || cell.Rich != null || (cell.Flags & (CellFlags.ArrayAnchor | CellFlags.ArrayPart | CellFlags.TableAnchor)) != 0)
            return new FillLine.Item(FillLine.ItemKind.Other);
        return cell.Kind switch
        {
            ValueKind.Empty => default,
            ValueKind.Text => new FillLine.Item(FillLine.ItemKind.Text, Text: sheet[row, column].Text ?? ""),
            ValueKind.Number => Number(cell.Number, sheet.Workbook.Styles.Format(sheet.Workbook.Styles.CellFormat(cell.Style).NumberFormatId, sheet.Workbook.Culture).SystemSection),
            _ => new FillLine.Item(FillLine.ItemKind.Other),
        };

        static FillLine.Item Number(double number, FormatSection? date)
        {
            if (date == null)
                return new FillLine.Item(FillLine.ItemKind.Number, number);
            var clock = date.Tokens.Any(t => t.Kind is TokenKind.Hour or TokenKind.Minute or TokenKind.Second or TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds);
            var day = date.Tokens.Any(t => t.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Era or TokenKind.EraYear or TokenKind.Buddhist);
            return new FillLine.Item(day ? FillLine.ItemKind.Date : FillLine.ItemKind.Time, number, Clock: clock);
        }
    }

    /// <summary>The dialog Series (see <see cref="Worksheet.FillSeries(RangeRef, FillKind, double, double?, bool, bool)"/>).</summary>
    public static void Series(Worksheet sheet, RangeRef range, FillKind kind, double step, double? stop, bool rows, bool trend)
    {
        if (kind is FillKind.Copy or FillKind.Formats or FillKind.Values)
            throw new ArgumentOutOfRangeException(nameof(kind), kind, "A series is linear, of growth, of dates or filled on its own.");
        var book = sheet.Workbook;
        Ready(sheet);
        Locked(sheet, range);
        Refuse(sheet, range, merges: true, contents: true);
        var filled = false;
        for (var i = 0; i < (rows ? range.Rows : range.Columns); i++)
        {
            var line = rows ? range with { Row = range.Row + i, LastRow = range.Row + i } : range with { Column = range.Column + i, LastColumn = range.Column + i };
            var length = rows ? line.Columns : line.Rows;
            CellRef At(int k) => rows ? new CellRef(line.Row, line.Column + k) : new CellRef(line.Row + k, line.Column);
            var front = 0;
            while (front < length && sheet[At(front).Row, At(front).Column].Kind != ValueKind.Empty)
                front++;
            if (front == 0)
                continue;
            if (kind is FillKind.Automatic or FillKind.Series)
            {
                if (front < length)
                {
                    var source = rows ? line with { LastColumn = line.Column + front - 1 } : line with { LastRow = line.Row + front - 1 };
                    Fill(sheet, source, rows ? line with { Column = source.LastColumn + 1 } : line with { Row = source.LastRow + 1 }, !rows, FillKind.Automatic);
                }
                continue;
            }
            if (sheet[line.Row, line.Column] is not { Kind: ValueKind.Number } first)
                continue;
            var style = sheet.StyleIndex(line.Row, line.Column);
            Func<int, double?> value = k => First(k);
            var begin = 1;
            if (trend && kind is FillKind.Linear or FillKind.Growth && trend)
            {
                var numbers = Enumerable.Range(0, front).Select(k => sheet[At(k).Row, At(k).Column]).TakeWhile(v => v.Kind == ValueKind.Number).Select(v => v.Number).ToArray();
                if (numbers.Length < 2)
                    continue;
                if (kind == FillKind.Growth && numbers.Any(n => n <= 0))
                    throw new InvalidOperationException("A growth trend needs numbers above zero.");
                double[] x = [.. Enumerable.Range(1, numbers.Length)];
                var fit = Calc.LeastSquares.Fit(kind == FillKind.Growth ? [.. numbers.Select(n => Math.Log(n))] : numbers, [x], constant: true, statistics: false);
                // A curve goes on by multiplying the value before (measured to the last digit).
                var (grown, factor) = (Math.Exp(fit.Intercept), Math.Exp(fit.Slopes[0]));
                value = kind == FillKind.Growth ? k => grown *= factor : k => fit.Intercept + fit.Slopes[0] * (k + 1);
                begin = 0;
            }
            for (var k = begin; k < length; k++)
            {
                if (value(k) is not { } number || !trend && stop is { } end && (Rising(k, number, first.Number) ? number > end : number < end))
                    break;
                var cell = At(k);
                var one = new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column);
                Contents(sheet, one);
                ref var target = ref sheet.Cells.Ensure(cell.Row, cell.Column);
                target.SetFormula(null);
                (target.Kind, target.Number, target.Item, target.Style) = (ValueKind.Number, number, null, style);
                filled = true;
            }

            double? First(int k) => kind switch
            {
                FillKind.Linear => first.Number + k * step,
                FillKind.Growth => first.Number * Math.Pow(step, k),
                _ => FillLine.Date(first.Number, kind, k, step, book.Date1904),
            };
        }
        if (!filled)
            return;
        sheet.Refit(range.Row, range.LastRow);
        RangeTables.Settle(book, null, (sheet, range), []);
        sheet.Round(range);
        Done(book, [sheet]);

        static bool Rising(int k, double number, double first) => number >= first;
    }

    /// <summary>Gives cells their contents alone; they keep their formats.</summary>
    static void PutContents(Worksheet sheet, List<Placed> list)
    {
        foreach (var placed in list)
        {
            if (placed.Cell.Kind == ValueKind.Empty && placed.Cell.Formula == null)
                continue;
            ref var cell = ref sheet.Cells.Ensure(placed.Row, placed.Column);
            var style = cell.Style;
            cell = placed.Cell;
            cell.Style = style;
            var key = Grid.Key(placed.Row, placed.Column);
            if (placed.Array != null)
                sheet.Arrays[key] = placed.Array;
            if (placed.Extra != null)
                sheet.Extras[key] = placed.Extra;
        }
        foreach (var row in list.Select(p => p.Row).Distinct())
            sheet.Refit(row, row);
        sheet.Workbook.FormulasChanged = true;
    }

    /// <summary>Gives cells the formats of others, their contents staying.</summary>
    static void PutFormats(Worksheet sheet, RangeRef part, Worksheet target, Func<int, int, CellRef> place, Dictionary<long, int>? styles = null)
    {
        var rows = new HashSet<int>();
        for (var r = part.Row; r <= part.LastRow; r++)
        {
            for (var c = part.Column; c <= part.LastColumn; c++)
            {
                // What a cell shows by its row or its column goes along (measured).
                var style = styles?[Grid.Key(r, c)] ?? sheet.FormatIndex(r, c);
                var to = place(r, c);
                rows.Add(to.Row);
                if (style != target.FormatIndex(to.Row, to.Column))
                    target.Cells.Ensure(to.Row, to.Column).Style = style;
            }
        }
        foreach (var row in rows)
            target.Refit(row, row);
        Relined(target, rows.Min(), rows.Max());
    }
}
