using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// Rejects changes of a shared workbook as Excel does (measured, questions/history): each is taken back by an edit of the
/// workbook, the later changes that need it before it, whoever made them and even if they were accepted; and each of these edits is
/// a change of its own in the log, followed by the number of the one it takes back.
/// </summary>
sealed class Rejection
{
    readonly Workbook book;
    readonly ChangeHistory history;
    readonly ChangeLog.Save save;
    readonly ChangeRecords records;

    /// <summary>The numbers of the changes that are out already: taken back, or lost to another one.</summary>
    readonly HashSet<int> settled;

    /// <summary>The changes up to the last one that still stands.</summary>
    int end;
    int last;

    Rejection(Workbook book, ChangeHistory history, ChangeLog.Save save, Func<Worksheet, int> number)
    {
        (this.book, this.history, this.save) = (book, history, save);
        records = new ChangeRecords(book, history.Log.Main, number);
        settled = [.. history.Entries.SelectMany(e => e.Losing)];
        (end, last) = (history.Entries.Count, history.Log.Last);
    }

    /// <summary>
    /// Rejects those of the changes given that can be, and puts what does it into a log; how many were taken back. The first of
    /// them goes first, then the last and so on back to the second: the order Excel takes them in (measured).
    /// </summary>
    public static int Of(Workbook book, ChangeHistory history, IReadOnlyList<ChangeHistory.Entry> meant, ChangeLog.Save save, Func<Worksheet, int> number)
    {
        var rejection = new Rejection(book, history, save, number);
        var list = meant.Where(e => !e.Reviewed && rejection.Stands(e)).ToList();
        if (list.Count == 0)
            return 0;
        rejection.Bounded();
        history.Renew();
        rejection.Reject(list[0]);
        for (var i = list.Count - 1; i > 0; i--)
            rejection.Reject(list[i]);
        return save.Records.Count(r => r.Undoes && r.Name != "rcft");
    }

    /// <summary>Whether a change can be rejected: sheets that were added stay, as do formats and notes, and what takes another change back.</summary>
    bool Stands(ChangeHistory.Entry entry) => entry.Listed && !entry.Record.Undoes && entry.Kind != TrackedChangeKind.SheetAdded && !settled.Contains(entry.Record.Id)
        && (entry.Sheet != null || entry.Kind == TrackedChangeKind.Name);

    /// <summary>A history that is too long is not rejected in part.</summary>
    void Bounded()
    {
        if (!history.Followed)
            throw new InvalidOperationException("The history is too long to be followed: its changes cannot be rejected.");
    }

    /// <summary>Takes a change back, and before it every later one that needs it, each with those that need that one.</summary>
    void Reject(ChangeHistory.Entry first)
    {
        var stack = new Stack<(ChangeHistory.Entry Entry, int Next)>();
        stack.Push((first, first.Index + 1));
        while (stack.TryPop(out var top))
        {
            if (!Stands(top.Entry))
                continue;
            while (end > 0 && !Stands(history.Entries[end - 1]))
                end--;
            var next = top.Next;
            while (next < end && !(Stands(history.Entries[next]) && Needs(history.Entries[next], top.Entry)))
                next++;
            history.Spend((next - top.Next) * 10L);
            if (next < end)
            {
                stack.Push((top.Entry, next + 1));
                stack.Push((history.Entries[next], next + 1));
                continue;
            }
            Undo(top.Entry);
            settled.Add(top.Entry.Record.Id);
        }
    }

    /// <summary>
    /// Whether a later change has to go before another one can: one of the same cell, sheet or name, one that took its cells away, and one
    /// that was made in lines it put in or in cells it had moved away.
    /// </summary>
    static bool Needs(ChangeHistory.Entry later, ChangeHistory.Entry entry) =>
        later.On?.Contains(entry) == true || entry.Spots.Exists(s => s.Taken == later.Record.Id) || entry.From?.Taken == later.Record.Id
        || later.Kind == entry.Kind && entry.Kind switch
        {
            TrackedChangeKind.Cell => ReferenceEquals(later.Spots[0], entry.Spots[0]),
            TrackedChangeKind.SheetRenamed => ReferenceEquals(later.Sheet, entry.Sheet),
            TrackedChangeKind.Name => ReferenceEquals(later.Owner, entry.Owner) && string.Equals(later.Name, entry.Name, StringComparison.OrdinalIgnoreCase),
            _ => false,
        };

    /// <summary>Takes a change back whose dependents are out.</summary>
    void Undo(ChangeHistory.Entry entry)
    {
        switch (entry.Kind)
        {
            case TrackedChangeKind.Cell when !entry.Spots[0].Gone:
            {
                var (sheet, at) = (entry.Spots[0].Sheet, entry.Spots[0].Area.First);
                var held = Held(entry.Old, at);
                Put(sheet, at, held);
                // A format that came with what was typed (a date's) goes with it.
                var format = entry.Record.Element.Element(history.Log.Main + "odxf");
                if (format is { HasElements: true })
                    sheet.Restyle(new RangeRef(at), style => LoggedFormat.Place(book.Styles, style, format));
                Done(records.Cell(++last, sheet, at, null, held, null, true, null, format), entry, sheet);
                break;
            }
            case TrackedChangeKind.RowsInserted or TrackedChangeKind.ColumnsInserted when !entry.Spots[0].Gone:
            {
                // One by one from the last, as the log has it.
                var rows = entry.Kind == TrackedChangeKind.RowsInserted;
                var (sheet, area) = (entry.Spots[0].Sheet, entry.Spots[0].Area);
                var each = new List<XElement>();
                for (var i = rows ? area.LastRow : area.LastColumn; i >= (rows ? area.Row : area.Column); i--)
                {
                    history.Spend(10_000);
                    Bounded();
                    each.Add(records.Lines(++last, ChangeHistory.Lines(sheet, rows, false, rows ? new RangeRef(i, 0, i, Grid.Columns - 1) : new RangeRef(0, i, Grid.Rows - 1, i)), true));
                }
                Apply(ChangeHistory.Lines(sheet, rows, false, area));
                foreach (var record in each)
                    Done(record, entry, sheet);
                break;
            }
            case TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted:
            {
                var (sheet, line) = (entry.Spots[0].Sheet, entry.Spots[0].Area);
                var away = history.Away(entry);
                var edit = ChangeHistory.Lines(sheet, entry.Kind == TrackedChangeKind.RowsDeleted, true, line, plain: true);
                Apply(edit);
                var element = entry.Record.Element;
                var main = element.Name.Namespace;
                var look = LoggedFormat.Place(book.Styles, 0, element.Elements(main + "rfmt").FirstOrDefault(e => ChangeLog.Flag(e, "xfDxf"))?.Element(main + "dxf"));
                if (look != 0)
                    sheet.Restyle(line, _ => look);
                Put(sheet, away);
                var record = records.Lines(++last, edit, true);
                record.Add(GiveBack(entry, edit));
                record.Add(records.Line(edit, true));
                Done(record, entry, sheet);
                break;
            }
            case TrackedChangeKind.CellsMoved when entry.From is { } from && !entry.Spots[0].Gone:
            {
                var to = entry.Spots[0];
                var away = history.Away(entry);
                var move = new BlockMove(to.Sheet, to.Area, from.Sheet, from.Area.First);
                Spend(move);
                RangeEditor.Move(move.Sheet, move.Block, move.Target, move.Destination.First);
                Put(to.Sheet, away);
                var record = records.Move(++last, move, true);
                record.Add(GiveBack(entry, move));
                record.Add(records.Contents(to.Sheet, move.Block));
                Done(record, entry, to.Sheet);
                break;
            }
            case TrackedChangeKind.SheetRenamed when book.Sheet(entry.OldName) is not { } other || ReferenceEquals(other, entry.Sheet):
            {
                var (sheet, name) = (entry.Sheet!, entry.Sheet!.Name);
                book.RenameSheet(sheet, entry.OldName);
                history.Renamed(name, sheet);
                Done(records.Renamed(++last, sheet, name, entry.OldName, true), entry, sheet);
                break;
            }
            case TrackedChangeKind.Name:
            {
                var now = book.Names.FirstOrDefault(n => ReferenceEquals(n.Sheet, entry.Owner) && string.Equals(n.Name, entry.Name, StringComparison.OrdinalIgnoreCase));
                var (before, wasHidden) = (now?.Text, now?.Hidden ?? false);
                string? wanted = null;
                var hidden = ChangeLog.Flag(entry.Record.Element, "oldHidden");
                if (entry.Old.Formula != null)
                {
                    wanted = entry.Old.Parts is { } parts ? FormulaWriter.Write(parts.Parts, 0, 0) : entry.Old.Formula;
                    book.Names.Put(entry.Name, wanted, entry.Owner).Hidden = hidden;
                }
                else if (now != null)
                    book.Names.Remove(entry.Name, entry.Owner);
                Done(records.Name(++last, entry.Name, entry.Owner, before, wanted, wasHidden, hidden && wanted != null, true), entry, null);
                break;
            }
        }
    }

    /// <summary>
    /// Counts what an edit costs that goes through all formulas of the workbook and moves the cells of its sheets: a history of many such edits
    /// for a large workbook would never come to its end.
    /// </summary>
    void Spend(CellEdit edit)
    {
        history.Spend(20_000 + 10 * (book.Sheets.Sum(s => s.Cells.Count()) + edit.Sheets.Sum(s => s.Cells.Count())));
        Bounded();
    }

    void Apply(LineEdit edit)
    {
        Spend(edit);
        CellEditor.Apply(edit);
    }

    /// <summary>Keeps what took a change back: its record and behind it the number of the change.</summary>
    void Done(XElement record, ChangeHistory.Entry entry, Worksheet? sheet)
    {
        foreach (var element in new[] { record, records.Undone(entry.Record.Id, sheet) })
        {
            var made = new ChangeLog.Record(save, element);
            save.Records.Add(made);
            history.Add(made, entry.Record.Id);
        }
        Bounded();
    }

    /// <summary>What a cell held before a change, with its formula as it reads there now.</summary>
    static LoggedCell? Held(ChangeHistory.Content content, CellRef at)
    {
        if (content.Formula == null)
            return content.Value.Kind == ValueKind.Empty ? null : new LoggedCell(at, content.Value, content.Rich, null);
        var formula = content.Parts is { } written ? FormulaWriter.Write(written.Parts, written.Row, written.Column) : content.Formula;
        return new LoggedCell(at, CellValue.Empty, null, formula) { Fills = content.Fills };
    }

    static void Put(Worksheet sheet, CellRef at, LoggedCell? held)
    {
        // A cell an array formula fills is changed with all of them; the others get back what the log holds of each.
        foreach (var (_, array) in sheet.Arrays.ToList())
        {
            if (!array.Range.IsSingleCell && array.Range.Contains(at))
                sheet.ClearCells(array.Range, CellClear.Contents);
        }
        if (held == null)
            sheet.ClearCells(new RangeRef(at), CellClear.Contents);
        else
            held.Put(sheet, at);
    }

    void Put(Worksheet sheet, List<ChangeHistory.Kept> away)
    {
        foreach (var cell in away)
        {
            if (cell.Held != null)
                Put(sheet, cell.Cell, cell.Held);
            if (LoggedFormat.Place(book.Styles, 0, cell.Look) is not 0 and var look)
                sheet.Restyle(new RangeRef(cell.Cell), _ => look);
        }
    }

    // ---------------------------------------------------------------- references

    /// <summary>
    /// Gives formulas the references again that lost their cells to a change that was taken back. Excel does so only for those
    /// whose place in the formula its log names, the first of several operands (measured: =A5*2 has its A5 back, =1+A5 stays =1+#REF!, and a
    /// range that lost its last row stays without it); the engine finds the others where the formula leaves no doubt.
    /// </summary>
    /// <returns>The references for the record of what takes the change back: all of them, as they are named now.</returns>
    List<XElement> GiveBack(ChangeHistory.Entry entry, CellEdit back)
    {
        var elements = new List<XElement>();
        foreach (var loss in entry.Lost)
        {
            if (Formula(loss, back) is not { } place)
                continue;
            var left = loss.Left is { Gone: false } spot ? (Sheet: spot.Sheet, Area: (RangeRef?)spot.Area) : (Sheet: null!, Area: null);
            if (left.Area is { } part)
                left.Area = back.Map(ref left.Sheet, ref part, false) == Fate.Lost ? null : part;
            var area = history.Wanted(entry, loss.Reference.Area, left.Area) ?? loss.Reference.Area;
            elements.Add((loss.Reference with { Area = area, Cell = new CellRef(place.Row, place.Column) }).Element(history.Log.Main, records.Number));
        }
        foreach (var group in entry.Lost.GroupBy(l => Formula(l, back)))
        {
            // The log lists the last reference of a formula first.
            var losses = group.Reverse().ToList();
            if (group.Key is not { } place)
                continue;
            if (place.Name is { } text)
            {
                var name = book.Names.FirstOrDefault(n => ReferenceEquals(n.Sheet, place.Sheet) && string.Equals(n.Name, text, StringComparison.OrdinalIgnoreCase));
                if (name?.Parts is not { } parts || Given(entry, back, losses, parts, null, 0, 0, () => Pending(entry, l => Formula(l, back) == place)) is not { } given)
                    continue;
                name.Text = FormulaWriter.Write(given, 0, 0);
                name.Reset();
                book.NamesChanged();
            }
            else
            {
                var (sheet, row, column) = (place.Sheet!, place.Row, place.Column);
                if (FormulaAt(sheet, row, column) is not { } formula || FormulaText.Parts(formula) is not { } parts
                    || Given(entry, back, losses, parts, sheet, row, column, () => Pending(entry, l => Formula(l, back) == place)) is not { } given)
                    continue;
                sheet.Cells.Edit(row, column).SetFormula(new Formula(FormulaWriter.Write(given, row, column), row, column) { Parsed = given });
                sheet.Touch();
            }
            book.FormulasChanged = true;
        }
        book.Touched();
        return elements;
    }

    static Formula? FormulaAt(Worksheet sheet, int row, int column)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        return Unsafe.IsNullRef(in cell) ? null : cell.Formula;
    }

    /// <summary>Whose formula a reference stands in: the cell, where it is after an edit, or the defined name. Null where the cell is gone.</summary>
    static (Worksheet? Sheet, int Row, int Column, string? Name)? Formula(ChangeHistory.Loss loss, CellEdit edit)
    {
        if (loss.At is not { } at)
            return (loss.Reference.Sheet, 0, 0, loss.Reference.Name!.ToUpperInvariant());
        var (sheet, row, column) = (at.Sheet, at.Area.Row, at.Area.Column);
        return at.Gone || !edit.Place(ref sheet, ref row, ref column) ? null : (sheet, row, column, null);
    }

    /// <summary>The references a formula lost to other changes that still stand.</summary>
    List<ChangeHistory.Loss> Pending(ChangeHistory.Entry entry, Func<ChangeHistory.Loss, bool> same) =>
        !history.Spend(history.Entries.Count * 20L) ? [] : [.. history.Entries.Where(e => e != entry && e.Lost.Count > 0 && Stands(e)).SelectMany(e => e.Lost).Where(l => l.Left == null && same(l))];

    ParsedFormula? Given(ChangeHistory.Entry entry, CellEdit back, List<ChangeHistory.Loss> losses, ParsedFormula formula, Worksheet? sheet, int row, int column, Func<List<ChangeHistory.Loss>> pending)
    {
        var operands = FormulaOperands.Of(formula);
        var made = new Dictionary<Node, Node>(ReferenceEqualityComparer.Instance);
        var of = entry.Kind == TrackedChangeKind.CellsMoved ? entry.Spots[0].Sheet : entry.Sheet!;

        // References that lost only an edge: those that name what is left.
        foreach (var loss in losses.Where(l => l.Left != null))
        {
            var (at, now) = (loss.Left!.Sheet, loss.Left.Area);
            if (loss.Left.Gone || back.Map(ref at, ref now, false) == Fate.Lost || history.Wanted(entry, loss.Reference.Area, now) is not { } wanted || wanted == now)
                continue;
            var node = operands.Select(o => o.Node).OfType<RefNode>().FirstOrDefault(n => !made.ContainsKey(n) && n.Resolve(row, column) == now && ReferenceEquals(Of(n.Sheet, sheet), at));
            if (node != null)
                made[node] = loss.Reference.For(wanted, node.Sheet, node.Space, row, column);
        }

        // Those that lost all: the errors in their places, where it is certain which is whose.
        var whole = losses.Where(l => l.Left == null).ToList();
        var holes = operands.Where(o => o.Node is ErrorNode).ToList();
        if (whole.Count > 0 && holes.Count != whole.Count)
        {
            foreach (var other in pending())
            {
                var at = other.Reference.Token < 0 ? -1 : holes.FindIndex(h => h.Token == other.Reference.Token);
                if (at >= 0)
                    holes.RemoveAt(at);
            }
        }
        if (whole.Count > 0 && holes.Count != whole.Count)
        {
            holes = [.. whole.Select(l => l.Reference.Token < 0 ? default : holes.Find(h => h.Token == l.Reference.Token))];
        }
        for (var i = 0; i < whole.Count; i++)
        {
            if (holes[i].Node is not ErrorNode hole || !hole.Text.StartsWith('#') != whole[i].Reference.Prefixed || history.Wanted(entry, whole[i].Reference.Area, null) is not { } wanted)
                continue;
            made[hole] = whole[i].Reference.For(wanted, whole[i].Reference.Prefixed ? ReferenceRewriter.Prefix(of) : null, hole.Space, row, column);
        }
        return made.Count == 0 ? null : new Exchanged(made).Of(formula);
    }

    /// <summary>The sheet a reference names, its formula's own where it names none.</summary>
    Worksheet? Of(SheetPrefix? prefix, Worksheet? own) => prefix == null ? own : prefix is { Book: null, First: { } first, Last: null } ? book.Sheet(first) : null;

    /// <summary>A formula with other operands in place of some.</summary>
    sealed class Exchanged(Dictionary<Node, Node> made) : NodeRewriter
    {
        public ParsedFormula Of(ParsedFormula formula) => new(Visit(formula.Root), formula.Trailing);
        protected override Node Reference(RefNode node) => made.GetValueOrDefault(node) ?? node;
        protected override Node Error(ErrorNode node) => made.GetValueOrDefault(node) ?? node;
    }
}
