using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Editing;

// Copies cells as Excel's Paste Special puts them in: over a range as often as it holds them, only some of what they
// have, combined with what is there, with rows and columns exchanged.
static partial class RangeEditor
{
    /// <summary>Where cells go that are copied with rows and columns exchanged.</summary>
    sealed class Turning(RangeRef range, CellRef first) : Mapping(0, 0, new Relocation())
    {
        readonly Transposition transposition = new();

        public override CellRef Cell(int row, int column) => new(first.Row + column - range.Column, first.Column + row - range.Row);

        public override RangeRef Range(RangeRef range) => new(Cell(range.Row, range.Column), Cell(range.LastRow, range.LastColumn));

        public override ParsedFormula Formula(ParsedFormula formula, int row, int column) => transposition.At(formula, row, column, Cell(row, column).Row, Cell(row, column).Column);
    }

    /// <summary>Copies a range onto another (see <see cref="Worksheet.CopyCells(RangeRef, Worksheet, RangeRef, PasteOptions)"/>); gives the cells written.</summary>
    public static RangeRef Paste(Worksheet sheet, RangeRef range, Worksheet target, RangeRef destination, PasteOptions options)
    {
        var (kind, transpose) = (options.Kind, options.Transpose);
        var (rows, columns) = transpose ? (range.Columns, range.Rows) : (range.Rows, range.Columns);
        // As often as the range holds them, once where it is neither one line nor some times as large in a direction (measured).
        var fits = (destination.Rows == 1 || destination.Rows % rows == 0) && (destination.Columns == 1 || destination.Columns % columns == 0);
        var (down, right) = fits ? (Math.Max(destination.Rows / rows, 1), Math.Max(destination.Columns / columns, 1)) : (1, 1);
        var placed = Place(new RangeRef(0, 0, rows * down - 1, columns * right - 1), destination.First);
        if (kind == PasteKind.All && options is { Operation: PasteOperation.None, SkipBlanks: false, Transpose: false } && down == 1 && right == 1)
        {
            Copy(sheet, range, target, destination.First);
            return placed;
        }
        Ready(sheet);
        Ready(target);
        if (kind == PasteKind.ColumnWidths)
        {
            var widths = Enumerable.Range(range.Column, range.Columns).Select(c => (double?)sheet.ColumnWidth(c)).ToList();
            for (var c = 0; c < placed.Columns; c++)
                target.SetColumnWidth(placed.Column + c, placed.Column + c, widths[c % widths.Count]);
            return placed;
        }
        var whole = kind is PasteKind.All or PasteKind.AllExceptBorders;
        var values = kind is PasteKind.Values or PasteKind.ValuesAndNumberFormats;
        var contents = whole || values || kind is PasteKind.Formulas or PasteKind.FormulasAndNumberFormats;
        var looks = whole || kind == PasteKind.Formats;
        Locked(target, placed);
        Refuse(target, placed, merges: contents || looks, contents);
        // Cells copied among themselves come again beside where they are, or lie in one of the places (measured).
        var among = ReferenceEquals(sheet, target) && placed.Intersects(range) && (down > 1 || right > 1);
        if (among && (transpose || !placed.Contains(range) || (range.Row - placed.Row) % rows != 0 || (range.Column - placed.Column) % columns != 0))
            throw new InvalidOperationException(Refusals.Overlapping);
        if (contents && transpose && sheet.Arrays.Values.Any(a => !a.Dynamic && !a.Range.IsSingleCell && a.Range.Intersects(range)))
            throw new InvalidOperationException(Refusals.Array);
        var book = sheet.Workbook;
        // Formats alone may come as often as the sheet has cells; of everything else there is no room for so many (Excel refuses a cell copied onto all of its sheet, too).
        if (contents && (long)down * right * (transpose ? range.Count : 1) > MostCells)
            throw TooMany();
        var carried = !transpose && !options.SkipBlanks && Looks.For(placed);
        var once = carried && !contents && (long)down * right > 1 << 16;
        var mappings = new List<Mapping>();
        var relocation = new Relocation();
        for (var i = 0; i < (once ? 1 : down); i++)
        {
            for (var j = 0; j < (once ? 1 : right); j++)
            {
                var first = new CellRef(placed.Row + i * rows, placed.Column + j * columns);
                if (among && first == range.First)
                    continue;
                mappings.Add(transpose ? new Turning(range, first) : new Mapping(first.Row - range.Row, first.Column - range.Column, relocation));
            }
        }
        // The cell of the range a cell written comes from.
        CellRef Source(int row, int column)
        {
            var (r, c) = ((row - placed.Row) % rows, (column - placed.Column) % columns);
            return transpose ? new CellRef(range.Row + c, range.Column + r) : new CellRef(range.Row + r, range.Column + c);
        }

        // Everything is taken before anything is written: the cells may be written over themselves.
        var cells = new List<Placed>();
        var formats = new List<(int Row, int Column, int Style)>();
        if (contents)
        {
            var made = new Dictionary<(Formula, string), Formula>();
            var taken = values ? Values(sheet, range) : null;
            foreach (var mapping in mappings)
            {
                var there = mapping.Range(range);
                var copies = taken == null ? Copies(sheet, range, mapping, made) : [.. taken.Select(v => At(v, mapping.Cell(v.Row, v.Column)))];
                if (cells.Count + copies.Count > MostCells)
                    throw TooMany();
                if (whole && !options.SkipBlanks && !carried)
                    formats.AddRange(transpose ? Turned(sheet, target, there, copies, Source) : Formats(sheet, range, target, there, copies));
                cells.AddRange(copies);
            }
            if (options.SkipBlanks)
                cells.RemoveAll(c => c.Cell.Kind == ValueKind.Empty && c.Cell.Formula == null);
            if (options.Operation != PasteOperation.None)
                Combine(sheet, target, placed, cells, options, whole, Source);
        }
        if (kind == PasteKind.AllExceptBorders)
            KeepBorders(target, cells, formats);
        var numbered = kind is PasteKind.FormulasAndNumberFormats or PasteKind.ValuesAndNumberFormats;
        var shown = carried && (looks || numbered) ? new Looks(sheet, range) : null;
        var numbers = numbered && shown == null ? NumberFormats(sheet, target, placed, cells, options.SkipBlanks, Source) : [];
        var merges = looks ? Merges(sheet).Select(m => m.Intersect(range)).OfType<RangeRef>().Where(m => !m.IsSingleCell).ToList() : [];
        if (once && merges.Count > 0)
            throw TooMany();
        var links = whole ? Links(sheet, range) : [];
        var sparklines = whole && !transpose ? RangeSparklines.Of(sheet, range) : [];
        var sizes = looks && !transpose ? Sizes.Of(sheet, range) : null;
        var notes = whole || kind == PasteKind.Notes ? CommentEdits.Notes(sheet, range) : [];
        // Pictures, shapes and controls go with cells pasted whole, once to each place (measured with a copy onto four).
        var objects = kind == PasteKind.All && !transpose ? ObjectCopies.Of(sheet, range) : [];
        if ((long)mappings.Count * (links.Count + sparklines.Count + notes.Count + objects.Count) > 1 << 18)
            throw TooMany();
        var pieces = (looks || kind == PasteKind.Validations) && !among
            ? Pieces(sheet, range, part => Places(part, range, mappings, down, right, rows, columns), mappings[0]).Where(p => whole || p.Kind is "dataValidations" or NewerValidations == (kind == PasteKind.Validations)).ToList() : [];

        // Cells that take nothing keep what they have.
        var areas = options.SkipBlanks && contents ? Rectangles(cells) : among ? [.. Outside(placed, range)] : (List<RangeRef>)[placed];
        var kept = among && links.Count == 0 ? Links(target, placed) : [];
        foreach (var area in areas)
        {
            if (whole)
                Overwrite(target, area, CellClear.All, erase: true);
            else if (contents)
                Contents(target, area);
            else if (kind == PasteKind.Notes)
                CommentEdits.Rewrite(new Overwrite(target, area));
            else if (!book.Refuses)
            {
                if (kind == PasteKind.Formats)
                    RemoveMerges(target, area);
                var edit = new Overwrite(target, area);
                SheetMarkup.Rewrite(target, edit, new ReferenceRewriter(book, edit), kind == PasteKind.Formats ? SheetMarkup.Kinds.Conditions : SheetMarkup.Kinds.Validations);
            }
        }
        var sheetStyles = target.Workbook.Styles;
        shown?.Put(target, placed, numbered ? (style, old) => sheetStyles.EnsureCellFormat(old, sheetStyles.CellFormat(style).NumberFormatId)
            : kind == PasteKind.AllExceptBorders ? (style, old) => sheetStyles.CellFormat(style).BorderId == sheetStyles.CellFormat(old).BorderId ? style : sheetStyles.EnsureBorders(style, sheetStyles.CellFormat(old).Border) : null);
        if (whole)
            Put(target, cells, formats);
        else if (contents)
        {
            PutContents(target, cells);
            foreach (var (r, c, style) in numbers)
                target.Cells.Ensure(r, c).Style = style;
        }
        else if (kind == PasteKind.Formats && shown == null)
        {
            var styles = ReferenceEquals(sheet, target) && range.Intersects(placed) ? Styles(sheet, range) : null;
            foreach (var mapping in mappings)
                PutFormats(sheet, range, target, mapping.Cell, styles);
        }
        sizes?.Put(target, placed);
        AddMerges(target, [.. mappings.SelectMany(m => merges.Select(m.Range))]);
        // Links under cells written from beside them stay (measured).
        if (whole && kept.Count > 0)
            AddLinks(target, target, [.. kept.Where(l => !Links(target, l.Range).Any())], 0, 0);
        foreach (var mapping in mappings)
        {
            AddLinks(sheet, target, [.. links.Select(l => l with { Range = mapping.Range(l.Range) })], 0, 0);
            foreach (var note in notes)
            {
                var to = mapping.Cell(note.Cell.Row, note.Cell.Column);
                CommentEdits.Copy(sheet, target, [note], to.Row - note.Cell.Row, to.Column - note.Cell.Column);
            }
            ObjectCopies.Put(target, objects, mapping.Range(range).Row - range.Row, mapping.Range(range).Column - range.Column);
        }
        if (sparklines.Count > 0)
            RangeSparklines.Copy(sheet, target, sparklines, [.. mappings.Select(m => m.Range(range)).Select(r => (r.Row - range.Row, r.Column - range.Column))]);
        AddPieces(target, pieces);
        if (among && (looks || kind == PasteKind.Validations))
        {
            // The rules of cells that come again beside themselves reach over the cells written, as they do when filled.
            var rules = whole ? SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations : looks ? SheetMarkup.Kinds.Conditions : SheetMarkup.Kinds.Validations;
            var line = range with { Row = placed.Row, LastRow = placed.LastRow };
            foreach (var area in Outside(line, range))
                SheetMarkup.Extend(sheet, range, area, down: true, rules);
            foreach (var area in Outside(placed, line))
                SheetMarkup.Extend(sheet, line, area, down: false, rules);
        }
        if (contents)
        {
            TableEditor.Grow(target, placed, right: false);
            RangeTables.Settle(book, null, (target, placed), []);
            book.ReadLinked(target, placed);
        }
        target.Round(placed);
        Done(book, [target]);
        return placed;
    }

    /// <summary>The cells a part of the range goes to: one range where it reaches from edge to edge of the range that comes again beside it.</summary>
    static IEnumerable<RangeRef> Places(RangeRef part, RangeRef range, List<Mapping> mappings, int down, int right, int rows, int columns)
    {
        var first = mappings[0].Range(part);
        var (high, wide) = (first.Rows == rows, first.Columns == columns);
        if ((long)(high ? 1 : down) * (wide ? 1 : right) > 1 << 20)
            throw TooMany();
        for (var i = 0; i < (high ? 1 : down); i++)
        {
            for (var j = 0; j < (wide ? 1 : right); j++)
            {
                var there = Offset(first, i * rows, j * columns);
                yield return new RangeRef(there.Row, there.Column, high ? there.Row + rows * down - 1 : there.LastRow, wide ? there.Column + columns * right - 1 : there.LastColumn);
            }
        }
    }

    /// <summary>The values of the cells of a range alone: what their formulas gave, texts without the looks of their parts.</summary>
    static List<Placed> Values(Worksheet sheet, RangeRef range)
    {
        var list = new List<Placed>();
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                var cell = row.Cells[i];
                var copy = new Cell { Style = cell.Style, Column = cell.Column, Kind = cell.Kind, Number = cell.Number, Item = cell.Rich ?? cell.Cube ?? (object?)(cell.Kind == ValueKind.Text ? sheet[r, cell.Column].Text : null) };
                list.Add(new Placed { Row = r, Column = cell.Column, Cell = copy });
            }
        }
        return list;
    }

    static Placed At(Placed value, CellRef place)
    {
        var cell = value.Cell;
        cell.Column = (ushort)place.Column;
        return new Placed { Row = place.Row, Column = place.Column, Cell = cell };
    }

    /// <summary>The formats the cells the sheet does not have give their places, rows and columns exchanged.</summary>
    static IEnumerable<(int Row, int Column, int Style)> Turned(Worksheet sheet, Worksheet target, RangeRef there, List<Placed> copies, Func<int, int, CellRef> source)
    {
        var had = copies.Select(c => Grid.Key(c.Row, c.Column)).ToHashSet();
        for (var r = there.Row; r <= there.LastRow; r++)
        {
            for (var c = there.Column; c <= there.LastColumn; c++)
            {
                if (had.Contains(Grid.Key(r, c)))
                    continue;
                var from = source(r, c);
                var style = sheet.StyleIndex(from.Row, from.Column);
                if (style != target.Inherited(r, c))
                    yield return (r, c, style);
            }
        }
    }

    /// <summary>Gives the formats to be put the borders their cells have.</summary>
    static void KeepBorders(Worksheet target, List<Placed> cells, List<(int Row, int Column, int Style)> formats)
    {
        var styles = target.Workbook.Styles;
        var made = new Dictionary<(int, int), int>();
        int Bordered(int style, int row, int column)
        {
            var old = target.StyleIndex(row, column);
            if (!made.TryGetValue((style, old), out var index))
                made[(style, old)] = index = styles.CellFormat(style).BorderId == styles.CellFormat(old).BorderId ? style : styles.EnsureBorders(style, styles.CellFormat(old).Border);
            return index;
        }
        foreach (var placed in cells)
            placed.Cell.Style = Bordered(placed.Cell.Style, placed.Row, placed.Column);
        for (var i = 0; i < formats.Count; i++)
            formats[i] = formats[i] with { Style = Bordered(formats[i].Style, formats[i].Row, formats[i].Column) };
    }

    /// <summary>The formats of cells that take the number formats of others alone.</summary>
    static List<(int Row, int Column, int Style)> NumberFormats(Worksheet sheet, Worksheet target, RangeRef placed, List<Placed> cells, bool skip, Func<int, int, CellRef> source)
    {
        var styles = target.Workbook.Styles;
        var list = new List<(int, int, int)>();
        foreach (var (r, c) in skip ? cells.Select(p => (p.Row, p.Column)) : from r in Enumerable.Range(placed.Row, placed.Rows) from c in Enumerable.Range(placed.Column, placed.Columns) select (r, c))
        {
            var from = source(r, c);
            var old = target.FormatIndex(r, c);
            var style = styles.EnsureCellFormat(old, styles.CellFormat(sheet.FormatIndex(from.Row, from.Column)).NumberFormatId);
            if (style != old)
                list.Add((r, c, style));
        }
        return list;
    }

    /// <summary>
    /// Works out what cells hold once others are added to them, taken from them, or multiply or divide them: a number,
    /// or a formula of both where one of them is a formula, each in parentheses. Blank cells count as zero, but for two
    /// blank ones; a text that reads as a number is that number, and a cell with any other stays as it is.
    /// </summary>
    static void Combine(Worksheet sheet, Worksheet target, RangeRef placed, List<Placed> cells, PasteOptions options, bool whole, Func<int, int, CellRef> source)
    {
        var had = cells.Select(c => Grid.Key(c.Row, c.Column)).ToHashSet();
        if (!options.SkipBlanks)
        {
            // The cells there that nothing is copied to are combined with nothing.
            for (var r = placed.Row; r <= Math.Min(placed.LastRow, target.Cells.RowCount - 1); r++)
            {
                if (target.Cells.Row(r) is not { } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    int c = row.Cells[i].Column;
                    if (c < placed.Column || c > placed.LastColumn || had.Contains(Grid.Key(r, c)))
                        continue;
                    var from = source(r, c);
                    cells.Add(new Placed { Row = r, Column = c, Cell = new Cell { Column = (ushort)c, Style = whole ? sheet.StyleIndex(from.Row, from.Column) : row.Cells[i].Style } });
                }
            }
        }
        var sign = options.Operation switch { PasteOperation.Add => '+', PasteOperation.Subtract => '-', PasteOperation.Multiply => '*', _ => '/' };
        foreach (var item in cells)
        {
            var (r, c) = (item.Row, item.Column);
            var old = target.Cells.TryGet(r, c, out var there) ? there : default;
            var given = item.Cell;
            item.Array = null;
            item.Extra = null;
            var made = new Cell { Column = given.Column, Style = given.Style };
            if (old is { Kind: ValueKind.Empty, Formula: null } && given is { Kind: ValueKind.Empty, Formula: null })
            {
                item.Cell = made;
                continue;
            }
            var (left, right) = (Term(old, target[r, c], r, c), Term(given, given.Kind == ValueKind.Text ? CellValue.From(Shared(given)) : Plain(given), r, c));
            if (left is not { } a || right is not { } b)
            {
                // Texts are no numbers: what is there stays.
                (made.Kind, made.Number, made.Item) = (old.Kind, old.Number, old.Held);
                if (old.Formula != null)
                    made.SetFormula(new Formula(FormulaText.At(old.Formula, r, c), r, c));
                item.Cell = made;
                continue;
            }
            if (a.Formula == null && b.Formula == null)
            {
                var result = sign switch { '+' => a.Number + b.Number, '-' => a.Number - b.Number, '*' => a.Number * b.Number, _ => a.Number / b.Number };
                made.SetValue(sign == '/' && b.Number == 0 ? CellValue.From(CellError.DivisionByZero) : double.IsFinite(result) ? CellValue.From(result) : CellValue.From(CellError.Number));
            }
            else
            {
                var formula = Text(a) + sign + Text(b);
                made.SetFormula(new Formula(formula, r, c));
                if (Volatility.Calls(formula, r, c, sheet.Workbook))
                    made.Flags |= CellFlags.Always;
            }
            item.Cell = made;
        }

        static string Text((string? Formula, double Number) term) => term.Formula is { } formula ? "(" + formula + ")" : Culture.EnUS.General(term.Number, 21);

        static CellValue Plain(Cell cell) => cell.Kind switch
        {
            ValueKind.Number => CellValue.From(cell.Number),
            ValueKind.Logical => CellValue.From(cell.Number != 0),
            _ => CellValue.Empty,
        };

        static string Shared(Cell cell) => cell.TextItem switch { string text => text, RichText rich => rich.Text, _ => cell.Cube?.Text ?? "" };

        (string? Formula, double Number)? Term(Cell cell, CellValue value, int r, int c)
        {
            if (cell.Formula != null)
                return (FormulaText.At(cell.Formula, r, c), 0);
            return cell.Kind switch
            {
                ValueKind.Empty => (null, 0),
                ValueKind.Number => (null, cell.Number),
                ValueKind.Text when target.Workbook.Culture.TryParseNumber(value.Text, target.Workbook.Date1904, (target.Workbook.Clock?.Invoke() ?? DateTime.Now).Year, out var number) => (null, number),
                _ => null,
            };
        }
    }

    /// <summary>Cells as few rectangles: runs in a row, those of rows below each other joined where they are alike.</summary>
    static List<RangeRef> Rectangles(List<Placed> cells)
    {
        var done = new List<RangeRef>();
        var open = new Dictionary<(int, int), RangeRef>();
        var last = -2;
        foreach (var row in cells.GroupBy(c => c.Row).OrderBy(g => g.Key))
        {
            if (row.Key != last + 1)
            {
                done.AddRange(open.Values);
                open.Clear();
            }
            last = row.Key;
            var next = new Dictionary<(int, int), RangeRef>();
            var columns = row.Select(c => c.Column).Distinct().Order().ToList();
            for (var i = 0; i < columns.Count;)
            {
                var from = i;
                while (++i < columns.Count && columns[i] == columns[i - 1] + 1)
                {
                }
                var run = (columns[from], columns[i - 1]);
                next[run] = open.Remove(run, out var above) ? above with { LastRow = row.Key } : new RangeRef(row.Key, run.Item1, row.Key, run.Item2);
            }
            done.AddRange(open.Values);
            open = next;
        }
        done.AddRange(open.Values);
        return done;
    }

    /// <summary>The formats of the cells of a range, for formats copied onto themselves.</summary>
    static Dictionary<long, int> Styles(Worksheet sheet, RangeRef range)
    {
        var styles = new Dictionary<long, int>();
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                styles[Grid.Key(r, c)] = sheet.FormatIndex(r, c);
        }
        return styles;
    }
}
