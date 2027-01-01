using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// Tells what was changed in a shared workbook since its history was written last, as the records Excel would have written: the
/// workbook as it was then is given the rows and columns put in and taken out, the cells moved, the sheets added and renamed
/// since in their order, and what its cells and names hold otherwise in the end are changes of theirs, as are the formats of the
/// cells. Changes of notes, which Excel keeps without listing them, are not told.
/// </summary>
sealed partial class OwnChanges
{
    readonly Workbook book, then;

    /// <summary>The sheets of the workbook as it was, by those of the workbook, and their numbers.</summary>
    readonly Dictionary<Worksheet, Worksheet> twins = [];
    readonly IReadOnlyDictionary<Worksheet, int> numbers;
    readonly Dictionary<Worksheet, int> numbered = [];
    readonly ChangeRecords records;
    readonly List<XElement> list = [];

    /// <summary>The sheets that were renamed, with the names they had.</summary>
    readonly List<(Worksheet Sheet, string Name)> renamed = [];
    int last;

    /// <param name="then">The workbook as it was, which is changed here.</param>
    /// <param name="numbers">The numbers the workbook's part gives its sheets.</param>
    OwnChanges(Workbook book, Workbook then, XNamespace main, IReadOnlyDictionary<Worksheet, int> numbers, int last)
    {
        (this.book, this.then, this.numbers, this.last) = (book, then, numbers, last);
        foreach (var sheet in book.Sheets)
        {
            if (sheet.Part != null && then.Sheets.FirstOrDefault(s => string.Equals(s.Part, sheet.Part, StringComparison.OrdinalIgnoreCase)) is { } twin)
                Twin(sheet, twin);
        }
        records = new ChangeRecords(then, main, s => numbered.GetValueOrDefault(s));
    }

    Worksheet Twin(Worksheet sheet, Worksheet twin)
    {
        (twins[sheet], numbered[twin]) = (twin, numbers.GetValueOrDefault(sheet));
        return twin;
    }

    /// <summary>The records of the changes, numbered on from the last one there is; none where nothing was changed that a history tells.</summary>
    public static List<XElement> Of(Workbook book, Workbook then, IReadOnlyList<SharedEdit> edits, XNamespace main, IReadOnlyDictionary<Worksheet, int> numbers, int last)
    {
        var own = new OwnChanges(book, then, main, numbers, last);
        own.Rename(edits);
        foreach (var edit in edits)
            own.Repeat(edit);
        foreach (var sheet in book.Sheets)
        {
            if (own.twins.TryGetValue(sheet, out var twin) && (sheet.Changed || edits.Count > 0))
            {
                own.Compare(sheet, twin);
                own.Looks(sheet, twin);
            }
        }
        own.Names();
        foreach (var (sheet, name) in own.renamed.Where(r => r.Sheet.Name != r.Name))
            own.list.Add(own.records.Renamed(++own.last, sheet, name, sheet.Name, false));
        return own.list;
    }

    /// <summary>Gives the sheets the names they have now: all of a log calls them so, and tells behind all else, and once for each sheet, that it was renamed (measured).</summary>
    void Rename(IReadOnlyList<SharedEdit> edits)
    {
        foreach (var named in edits.OfType<SheetNamed>())
        {
            if (!twins.TryGetValue(named.Sheet, out var twin))
                continue;
            if (!renamed.Exists(r => ReferenceEquals(r.Sheet, twin)))
                renamed.Add((twin, twin.Name));
            then.RenameSheet(twin, named.New);
        }
    }

    void Repeat(SharedEdit edit)
    {
        switch (edit)
        {
            case SheetMade made:
            {
                var twin = Twin(made.Sheet, then.Add(made.Sheet.Name, Math.Min(made.Position, then.Sheets.Count)));
                list.Add(records.Added(++last, twin, twin.Name, made.Position));
                break;
            }
            case CellsEdited { Edit: LineEdit lines } cells when twins.TryGetValue(lines.Sheet, out var twin):
                twin.Load();
                if (lines.Insert)
                {
                    var insert = new LineEdit(twin, lines.Rows, true, lines.At, lines.Count, lines.BandFirst, lines.BandLast);
                    list.Add(records.Lines(++last, insert, false));
                    CellEditor.Apply(insert);
                    break;
                }
                Before(twin, ChangeHistory.Area(lines), cells.Gone);
                Whole(twin, ChangeHistory.Area(lines), true);
                // Lines taken out together are one after the other in a log, each from the same place.
                for (var i = 0; i < lines.Count; i++)
                {
                    var taken = new LineEdit(twin, lines.Rows, false, lines.At, 1, lines.BandFirst, lines.BandLast) { Plain = true };
                    var record = records.Lines(++last, taken, false);
                    record.Add(records.Taken(taken));
                    list.Add(record);
                    CellEditor.Apply(taken);
                }
                break;
            case CellsEdited { Edit: BlockMove move } cells when twins.TryGetValue(move.Sheet, out var twin) && twins.TryGetValue(move.Target, out var target):
            {
                var moved = new BlockMove(twin, move.Block, target, move.Destination.First);
                twin.Load();
                target.Load();
                Before(target, moved.Destination, cells.Gone, moved.OnItsSheet ? moved.Block : null);
                Whole(twin, moved.Block, false);
                Whole(target, moved.Destination, false);
                var record = records.Move(++last, moved, false);
                record.Add(records.Covered(moved));
                list.Add(record);
                RangeEditor.Move(twin, move.Block, target, move.Destination.First);
                break;
            }
        }
    }

    /// <summary>
    /// Tells the changes of cells that a change takes away after them: a value typed into a row that was taken out later is a change
    /// before that one.
    /// </summary>
    /// <param name="gone">What the cells held when they went.</param>
    /// <param name="but">Cells that go nowhere: those that are moved.</param>
    void Before(Worksheet twin, RangeRef area, IReadOnlyList<LoggedCell> gone, RangeRef? but = null)
    {
        var held = gone.ToDictionary(c => (c.Cell.Row, c.Cell.Column));
        foreach (var at in Cells(twin, area).Concat(held.Keys).Distinct().Order().ToList())
        {
            if (but?.Contains(new CellRef(at.Row, at.Column)) != true)
                Cell(twin, new CellRef(at.Row, at.Column), held.GetValueOrDefault(at));
        }
    }

    static List<(int Row, int Column)> Cells(Worksheet sheet, RangeRef area)
    {
        var found = new List<(int, int)>();
        for (var r = area.Row; r <= Math.Min(area.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(area.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= area.LastColumn; i++)
                found.Add((r, row.Cells[i].Column));
        }
        return found;
    }

    /// <summary>Tells a cell's change, where it is one, and has the workbook as it was follow.</summary>
    void Cell(Worksheet twin, CellRef at, LoggedCell? now)
    {
        var before = LoggedCell.Of(twin, at.Row, at.Column);
        if (LoggedCell.Same(before, now))
            return;
        list.Add(records.Cell(++last, twin, at, before, now, twin.Style(at.Row, at.Column).NumberFormat(Culture.EnUS), false));
        // An array formula goes whole; its other cells keep the formula as the log has it.
        foreach (var array in twin.Arrays.Values.Where(a => !a.Range.IsSingleCell && a.Range.Contains(at)).ToList())
        {
            var held = LoggedCell.Of(twin, array.Range);
            twin.ClearCells(array.Range, CellClear.Contents);
            foreach (var cell in held)
                cell.Put(twin, cell.Cell);
        }
        if (now is null or { IsEmpty: true })
            twin.ClearCells(new RangeRef(at), CellClear.Contents);
        else
            now.Put(twin, at);
    }

    /// <summary>
    /// Array formulas that cells taken out or moved hold in part were cleared before them, or Excel had refused it: they are
    /// changes of their cells.
    /// </summary>
    void Whole(Worksheet twin, RangeRef area, bool lines)
    {
        foreach (var array in twin.Arrays.Values.Where(a => !a.Dynamic && !a.Range.IsSingleCell && a.Range.Intersects(area) && !area.Contains(a.Range)).ToList())
        {
            if (lines && (area.IsWholeRows ? array.Range.Row >= area.Row && array.Range.LastRow <= area.LastRow : array.Range.Column >= area.Column && array.Range.LastColumn <= area.LastColumn))
                continue;
            for (var r = array.Range.Row; r <= array.Range.LastRow; r++)
            {
                for (var c = array.Range.Column; c <= array.Range.LastColumn; c++)
                    Cell(twin, new CellRef(r, c), null);
            }
        }
    }

    /// <summary>What the cells of a sheet hold otherwise than they did.</summary>
    void Compare(Worksheet sheet, Worksheet twin)
    {
        sheet.Load();
        twin.Load();
        if (!sheet.HasCells || !twin.HasCells)
            return;
        for (var r = 0; r < Math.Max(sheet.Cells.RowCount, twin.Cells.RowCount); r++)
        {
            var (now, before) = (sheet.Cells.Row(r), twin.Cells.Row(r));
            var (i, k) = (0, 0);
            while (i < (now?.Count ?? 0) || k < (before?.Count ?? 0))
            {
                var (left, right) = (i < (now?.Count ?? 0) ? now!.Cells[i].Column : int.MaxValue, k < (before?.Count ?? 0) ? before!.Cells[k].Column : int.MaxValue);
                var column = Math.Min(left, right);
                var same = left == right && Alike(now!.Cells[i], before!.Cells[k]);
                if (left == column)
                    i++;
                if (right == column)
                    k++;
                if (same)
                    continue;
                var (held, had) = (LoggedCell.Of(sheet, r, column), LoggedCell.Of(twin, r, column));
                if (LoggedCell.Same(had, held))
                    continue;
                // A number format that came with what was typed (a date's) is told with it: rejecting the change takes it away again.
                var (look, looked) = (sheet.Style(r, column), twin.Style(r, column));
                var shown = look.NumberFormat(Culture.EnUS);
                var came = held is { Formula: null, Value.Kind: ValueKind.Number } && looked.NumberFormatCode == "General" && LoggedFormat.Typed(shown)
                    ? LoggedFormat.Number(book.Styles, look.NumberFormatCode, records.Main + "ndxf") : null;
                list.Add(records.Cell(++last, twin, new CellRef(r, column), had, held, shown, false, came != null ? LoggedFormat.Number(book.Styles, looked.NumberFormatCode, records.Main + "odxf") : null, came));
                if (came != null)
                    typed.Add((twin, new CellRef(r, column), came));
            }
        }
    }

    /// <summary>Whether two cells hold the same, as far as that is to be seen at a glance.</summary>
    static bool Alike(in Cell a, in Cell b) => !a.HasFormula && !b.HasFormula && ((a.Flags ^ b.Flags) & (CellFlags.ArrayPart | CellFlags.TableAnchor)) == 0 && a.Kind == b.Kind
        && a.Number.Equals(b.Number) && (a.Kind != ValueKind.Text || a.Item is string x && b.Item is string y && x == y);

    void Names()
    {
        var now = Of(book, s => twins.GetValueOrDefault(s));
        var before = Of(then, s => s);
        foreach (var key in now.Keys.Concat(before.Keys).Distinct().ToList())
        {
            var (had, has) = (before.GetValueOrDefault(key), now.GetValueOrDefault(key));
            if (had?.Text == has?.Text && had?.Hidden == has?.Hidden)
                continue;
            list.Add(records.Name(++last, (has ?? had)!.Name, key.Owner, had?.Text, has?.Text, had?.Hidden ?? false, has?.Hidden ?? false, false));
        }
    }

    /// <summary>The names of a workbook but Excel's own (print areas, filters), by their letters and the sheet they belong to.</summary>
    static Dictionary<(string Name, Worksheet? Owner), DefinedName> Of(Workbook book, Func<Worksheet, Worksheet?> twin)
    {
        var names = new Dictionary<(string, Worksheet?), DefinedName>();
        foreach (var name in book.Names.Where(n => !n.IsBuiltIn))
        {
            var owner = name.Sheet == null ? null : twin(name.Sheet);
            if (name.Sheet == null || owner != null)
                names.TryAdd((name.Name.ToUpperInvariant(), owner), name);
        }
        return names;
    }
}
