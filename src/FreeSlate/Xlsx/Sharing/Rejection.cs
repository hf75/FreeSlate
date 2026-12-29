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

    /// <summary>What took changes back.</summary>
    readonly List<ChangeHistory.Entry> made = [];
    int last;

    Rejection(Workbook book, ChangeHistory history, ChangeLog.Save save, Func<Worksheet, int> number)
    {
        (this.book, this.history, this.save) = (book, history, save);
        records = new ChangeRecords(book, history.Log.Main, number);
        last = history.Log.Last;
    }

    /// <summary>
    /// Rejects those of the changes given that can be, and puts what does it into a log; how many were taken back. The first of
    /// them goes first, then the last and so on back to the second, or the second and so on to the last where the first leaves cells that wait for
    /// a row or a column to come back: the order Excel takes them in (measured).
    /// </summary>
    public static int Of(Workbook book, ChangeHistory history, IReadOnlyList<ChangeHistory.Entry> meant, ChangeLog.Save save, Func<Worksheet, int> number)
    {
        var rejection = new Rejection(book, history, save, number);
        var list = meant.Where(e => !e.Reviewed && rejection.Stands(e)).ToList();
        if (list.Count == 0)
            return 0;
        rejection.Bounded();
        history.Renew();
        // What earlier rejections left open: the history's own formulas may have cells again they had lost.
        rejection.GiveBack();
        history.Await();
        var waiting = history.Awaiting;
        rejection.Reject(list[0]);
        if (history.Awaiting <= waiting)
            list.Reverse(1, list.Count - 1);
        for (var i = 1; i < list.Count; i++)
            rejection.Reject(list[i]);
        rejection.Bounded();
        if (rejection.made.Exists(e => e.Kind == TrackedChangeKind.SheetRenamed))
            rejection.made.ForEach(ChangeHistory.Rename);
        return save.Records.Count(r => r.Undoes && r.Name != "rcft");
    }

    /// <summary>Whether a change can be rejected: sheets that were added stay, as do formats and notes, and what takes another change back.</summary>
    bool Stands(ChangeHistory.Entry entry) => entry.Listed && !entry.Record.Undoes && entry.Kind != TrackedChangeKind.SheetAdded && !history.Settled.Contains(entry.Record.Id)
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
        var stack = new Stack<(ChangeHistory.Entry Entry, int After)>();
        stack.Push((first, first.Index));
        while (stack.TryPop(out var top))
        {
            if (!Stands(top.Entry))
                continue;
            ChangeHistory.Entry? next = null;
            foreach (var later in history.Needing(top.Entry, top.After))
            {
                history.Spend(10);
                if (later.Index > top.After && later.Index < (next?.Index ?? int.MaxValue) && Stands(later))
                    next = later;
            }
            if (next != null)
            {
                stack.Push((top.Entry, next.Index));
                stack.Push((next, next.Index));
                continue;
            }
            Undo(top.Entry);
            history.Settled.Add(top.Entry.Record.Id);
            GiveBack();
        }
    }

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
                var record = records.Lines(++last, edit, true);
                Apply(edit);
                Done(record, entry, sheet);
                var look = LineLook(entry);
                if (look != 0)
                    sheet.Restyle(line, _ => look);
                Put(sheet, away, look);
                record.Add(GiveBack(entry));
                // Cells that waited for the line come first, those that waited longest last (measured).
                var late = away.Where(c => c.From != entry && c.Held != null).Select(c => c.Cell).Distinct().Reverse().ToList();
                record.Add(late.Select(c => records.Contents(sheet, new RangeRef(c), look)));
                record.Add(records.Line(edit, true).Where(e => late.Count == 0 || !CellRef.TryParse((string?)e.Element(e.Name.Namespace + "nc")?.Attribute("r"), out var at) || !late.Contains(at)));
                break;
            }
            case TrackedChangeKind.CellsMoved when entry.From is { } from && !entry.Spots[0].Gone:
            {
                var to = entry.Spots[0];
                var away = history.Away(entry);
                var move = new BlockMove(to.Sheet, to.Area, from.Sheet, from.Area.First);
                var record = records.Move(++last, move, true);
                Spend(move);
                RangeEditor.Move(move.Sheet, move.Block, move.Target, move.Destination.First);
                Done(record, entry, to.Sheet);
                Put(to.Sheet, away, 0);
                record.Add(GiveBack(entry));
                record.Add(records.Contents(to.Sheet, move.Block));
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
                var now = Named(entry.Name, entry.Owner);
                var (before, wasHidden) = (now?.Text, now?.Hidden ?? false);
                string? wanted = null;
                var hidden = ChangeLog.Flag(entry.Record.Element, "oldHidden");
                if (entry.Old.Formula != null)
                {
                    wanted = entry.Old.Parts?.Text ?? entry.Old.Formula;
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
            var written = new ChangeLog.Record(save, element);
            save.Records.Add(written);
            if (history.Add(written, entry.Record.Id) is { } change)
                made.Add(change);
        }
        Bounded();
    }

    /// <summary>What a cell held before a change, with its formula as it reads there now.</summary>
    static LoggedCell? Held(ChangeHistory.Content content, CellRef at)
    {
        if (content.Formula == null)
            return content.Value.Kind == ValueKind.Empty ? null : new LoggedCell(at, content.Value, content.Rich, null);
        return new LoggedCell(at, CellValue.Empty, null, content.Parts?.Text ?? content.Formula) { Fills = content.Fills };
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

    /// <summary>The format of a line that was taken out, which the log leaves out where it says those of its cells.</summary>
    int LineLook(ChangeHistory.Entry entry)
    {
        var element = entry.Record.Element;
        var main = element.Name.Namespace;
        return LoggedFormat.Place(book.Styles, 0, element.Elements(main + "rfmt").FirstOrDefault(e => ChangeLog.Flag(e, "xfDxf"))?.Element(main + "dxf"));
    }

    /// <summary>Puts cells back a change had taken away, once it is taken back.</summary>
    /// <param name="line">The format they have there.</param>
    void Put(Worksheet sheet, List<ChangeHistory.Kept> away, int line)
    {
        // Their formulas name each other again, and themselves.
        GiveFormulas();
        ChangeHistory.Entry? from = null;
        var own = 0;
        foreach (var cell in away)
        {
            if (cell.Held != null)
                Put(sheet, cell.Cell, cell.Formula is { } formula ? cell.Held with { Formula = formula.Text } : cell.Held);
            if (from != cell.From)
                (from, own) = (cell.From, cell.From.Kind == TrackedChangeKind.CellsMoved ? 0 : LineLook(cell.From));
            if (LoggedFormat.Place(book.Styles, own, cell.Look) is var look && look != line)
                sheet.Restyle(new RangeRef(cell.Cell), _ => look);
        }
        history.Returned(away);
    }

    // ---------------------------------------------------------------- references

    /// <summary>
    /// Gives formulas of the workbook the references again that lost their cells to a change that was taken back. Excel does so only for
    /// those whose place in the formula its log names, the first of several operands (measured: =A5*2 has its A5 back, =1+A5 stays =1+#REF!,
    /// and a range that lost its last row stays without it); the engine finds the others where the formula leaves no doubt.
    /// </summary>
    /// <returns>The references for the record of what takes the change back: all of them, as they are named now.</returns>
    List<XElement> GiveBack(ChangeHistory.Entry entry)
    {
        var elements = new List<XElement>();
        foreach (var loss in entry.Lost)
        {
            if (loss.At is { Gone: true })
                continue;
            var area = history.Wanted(entry, loss.Reference.Area, loss.Left is { Gone: false } left ? left.Area : null, out _) ?? loss.Reference.Area;
            elements.Add((loss.Reference with { Area = area, Cell = loss.At?.Area.First ?? default }).Element(history.Log.Main, records.Number));
        }
        history.Waiting.AddRange(GiveBack(entry, entry.Lost.FindAll(l => !history.Waits(entry, l))).Select(l => (entry, l)));
        return elements;
    }

    /// <summary>
    /// Gives back what could not be before: the rows 4 to 6 were taken out one by one, and what a sum over them names is whole again
    /// once the last of them is back; a formula that came back with row 4 names row 5 again once that is back as well.
    /// </summary>
    void GiveBack()
    {
        GiveFormulas();
        bool Can(ChangeHistory.Entry entry, ChangeHistory.Loss loss) => loss.Left is not { Gone: true } && (loss.At is not { Gone: true } || !history.Holds(entry, loss, out _));
        for (var more = true; more && history.Waiting.Count > 0 && history.Spend(history.Waiting.Count * 200L);)
        {
            more = false;
            foreach (var group in history.Waiting.Where(w => Can(w.Entry, w.Loss)).GroupBy(w => w.Entry).ToList())
            {
                var given = group.Select(w => w.Loss).ToHashSet(ReferenceEqualityComparer.Instance);
                given.ExceptWith(GiveBack(group.Key, [.. group.Select(w => w.Loss)]));
                more |= history.Waiting.RemoveAll(w => given.Contains(w.Loss)) > 0;
            }
        }
    }

    /// <summary>Gives the formulas of the history back what can be given back, and with them those of the workbook that are the same.</summary>
    void GiveFormulas()
    {
        foreach (var (formula, before) in history.GiveBack())
            Put(formula, before);
    }

    /// <returns>Those that have to wait on: edges of areas that nothing is there of yet, and cells whose rows or columns another change has out.</returns>
    List<ChangeHistory.Loss> GiveBack(ChangeHistory.Entry entry, List<ChangeHistory.Loss> lost)
    {
        var waiting = new List<ChangeHistory.Loss>();
        foreach (var group in lost.GroupBy(ChangeHistory.Holder.Of))
        {
            // The log lists the last reference of a formula first.
            var losses = group.Reverse().ToList();
            if (!history.Holds(entry, losses[0], out var written))
            {
                if (written == null || Given(entry, losses, written.Parts, written.At?.Sheet, written.Home, written, waiting) is not { } parts)
                    continue;
                var before = written.Text;
                written.Parts = parts;
                Put(written, before);
            }
            else if (FormulaOf(group.Key) is { } own && Given(entry, losses, own, group.Key.Cell?.Sheet, group.Key.Cell?.Area.First ?? default, null, waiting) is { } given)
                Put(group.Key, given);
        }
        return waiting;
    }

    /// <summary>The formula a cell or a name of the workbook holds; null where it holds none.</summary>
    ParsedFormula? FormulaOf(ChangeHistory.Holder holder)
    {
        if (holder.Cell is not { } at)
            return Named(holder.Name, holder.Owner)?.Parts;
        ref readonly var cell = ref at.Sheet.Cells.Find(at.Area.Row, at.Area.Column);
        return Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula ? null : FormulaText.Parts(formula);
    }

    DefinedName? Named(string name, Worksheet? owner) => book.Names.Find(name, owner) is { } found && ReferenceEquals(found.Sheet, owner) ? found : null;

    /// <summary>Puts a formula of the history that has references again where the workbook holds it.</summary>
    /// <param name="before">How it read before; where something else stands by now nothing is put.</param>
    void Put(ChangeHistory.Written formula, string before)
    {
        if (formula.In is { Cell: not { Gone: true } } holder && FormulaOf(holder) is { } there)
        {
            var at = holder.Cell?.Area.First ?? default;
            if (FormulaWriter.Write(there, at.Row, at.Column) == before && FormulaParser.TryParse(formula.Text, at.Row, at.Column) is { } parts)
                Put(holder, parts);
        }
    }

    void Put(ChangeHistory.Holder holder, ParsedFormula formula)
    {
        if (holder.Cell is { } at)
        {
            var (sheet, row, column) = (at.Sheet, at.Area.Row, at.Area.Column);
            sheet.Cells.Edit(row, column).SetFormula(new Formula(FormulaWriter.Write(formula, row, column), row, column) { Parsed = formula });
            sheet.Touch();
        }
        else if (Named(holder.Name, holder.Owner) is { } name)
        {
            name.Text = FormulaWriter.Write(formula, 0, 0);
            name.Reset();
            book.NamesChanged();
        }
        book.FormulasChanged = true;
        book.Touched();
    }

    /// <summary>The places of the references a formula lost to other changes that still stand, as far as they are known.</summary>
    HashSet<int> Pending(ChangeHistory.Entry entry, ChangeHistory.Holder holder, ChangeHistory.Written? written, List<(Node Node, int Token, bool Valued)> operands)
    {
        var places = written == null ? [] : written.Open.ToHashSet();
        foreach (var (other, loss) in history.Lost(holder))
        {
            history.Spend(100);
            if (other != entry && Stands(other) && history.Holds(other, loss, out var its) == (written == null) && its == written && operands.FindIndex(o => o.Token == loss.Reference.Token) is >= 0 and var at)
                places.Add(at);
        }
        return places;
    }

    /// <summary>Whether a formula lost others of its references that are not given back yet.</summary>
    bool Open(ChangeHistory.Loss loss)
    {
        var holder = ChangeHistory.Holder.Of(loss);
        return history.Spend(history.Waiting.Count) && history.Waiting.Exists(w => !ReferenceEquals(w.Loss, loss) && ChangeHistory.Holder.Of(w.Loss) == holder);
    }

    /// <summary>A formula with the references again that a change had taken cells from; null where it is not certain which they are.</summary>
    /// <param name="written">The formula, where it is one of the history's.</param>
    /// <param name="waiting">Gets the edges of areas that others have taken whole, and what crosses rows or columns that are out.</param>
    ParsedFormula? Given(ChangeHistory.Entry entry, List<ChangeHistory.Loss> losses, ParsedFormula formula, Worksheet? sheet, CellRef home, ChangeHistory.Written? written, List<ChangeHistory.Loss> waiting)
    {
        var operands = FormulaOperands.Of(formula);
        var made = new Dictionary<Node, Node>(ReferenceEqualityComparer.Instance);
        var holes = operands.FindAll(o => o.Node is ErrorNode);

        // References that lost only an edge: the one the log says, or that which names what is left, or more by now.
        foreach (var loss in losses)
        {
            if (loss.Left is not { Gone: false } left)
                continue;
            var there = operands.Where(o => o.Node is RefNode node && !made.ContainsKey(node) && ReferenceEquals(Of(node.Sheet, sheet), left.Sheet) && node.Resolve(home.Row, home.Column).Contains(left.Area)).ToList();
            if (there.Count == 0)
            {
                // What it names may lack another edge still.
                if (holes.Count > 0 || Open(loss))
                    waiting.Add(loss);
                continue;
            }
            var node = there.Find(o => o.Token >= 0 && o.Token == loss.Reference.Token).Node ?? there.Find(o => ((RefNode)o.Node).Resolve(home.Row, home.Column) == left.Area).Node ?? there[0].Node;
            if (history.Given(entry, loss.Reference, node, sheet, home, out _) is { } reference)
                made[node] = reference;
        }

        // Those that lost all: the errors in their places, where it is certain which is whose.
        var whole = losses.FindAll(l => l.Left == null);
        if (whole.Count > 0 && holes.Count != whole.Count)
        {
            var others = Pending(entry, ChangeHistory.Holder.Of(whole[0]), written, operands);
            holes.RemoveAll(h => others.Contains(operands.IndexOf(h)));
        }
        if (whole.Count > 0 && holes.Count != whole.Count)
            holes = whole.ConvertAll(l => l.Reference.Token < 0 ? default : holes.Find(h => h.Token == l.Reference.Token));
        for (var i = 0; i < whole.Count; i++)
        {
            if (holes[i].Node is not ErrorNode hole || hole.Text.StartsWith('#') == whole[i].Reference.Prefixed)
                continue;
            if (history.Given(entry, whole[i].Reference, hole, sheet, home, out var waits) is { } reference)
                made[hole] = reference;
            else if (waits)
                waiting.Add(whole[i]);
        }
        return made.Count == 0 ? null : new ExchangedOperands(made).Of(formula);
    }

    /// <summary>The sheet a reference names, its formula's own where it names none.</summary>
    Worksheet? Of(SheetPrefix? prefix, Worksheet? own) => prefix == null ? own : prefix is { Book: null, First: { } first, Last: null } ? book.Sheet(first) : null;
}
