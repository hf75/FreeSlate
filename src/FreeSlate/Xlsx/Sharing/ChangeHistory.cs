using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// The changes of a shared workbook's history, each with where the cells it names are now: rows and columns put in and
/// taken out, cells moved and sheets renamed after it carry its cells and its formulas along, those of the history as well
/// as those made since the workbook was opened.
/// </summary>
sealed class ChangeHistory
{
    /// <summary>Cells a change names, followed through later changes.</summary>
    public sealed class Spot(int owner, int undone, Worksheet sheet, RangeRef area)
    {
        /// <summary>The number of the change, and of the one it takes back (0 for none).</summary>
        public readonly int Owner = owner, Undone = undone;
        public Worksheet Sheet = sheet;
        public RangeRef Area = area;

        /// <summary>The number of the change that took the cells out since; 0 where they are there. Excel lists #REF! for them.</summary>
        public int Taken;
        public bool Gone => Taken != 0 && Taken != Owner;

        /// <summary>How far behind the first of the lines it was that were taken out with it.</summary>
        public int Within;

        /// <summary>Whether its rows were taken out, or its columns; null where others were moved onto its cells.</summary>
        public bool? ByRows;

        /// <summary>The number of the change that took out its columns while its rows were out already, or the other way round, and how far behind the first of the lines it was; 0 for none.</summary>
        public int Crossed, Across;
        public bool CrossedByRows;

        /// <summary>Whether it stays where it is when the cells there are moved.</summary>
        public bool Still;

        /// <summary>
        /// The changes that took out the lines it is in without a trace: of lines that are out those that stood in their place by then, one after the
        /// other where the former were taken back; and those that took back that the lines were put in.
        /// </summary>
        public List<int>? Under;

        /// <summary>Whether the last of these still stands.</summary>
        public bool Covered;

        /// <summary>Lines of it that came back while the rest of it was out: the changes that had taken them, and what it was before each.</summary>
        public List<(Entry Taker, RangeRef Before)>? Owed;
    }

    /// <summary>A formula a change names: its references count from the cell it stood in then, wherever that cell is by now.</summary>
    public sealed class Written(ParsedFormula parts, CellRef home, Spot? at)
    {
        public ParsedFormula Parts = parts;
        readonly ParsedFormula former = parts;
        public CellRef Home => home;

        /// <summary>The cell; null for a defined name's formula.</summary>
        public Spot? At = at;

        /// <summary>Where the workbook holds it again, a change having been taken back; null where it does not.</summary>
        public Holder? In;

        /// <summary>The places among its references of those that lost all their cells and have none again yet.</summary>
        public readonly List<int> Open = [];

        /// <summary>The formula as it reads now.</summary>
        public string Text => FormulaWriter.Write(Parts, home.Row, home.Column);

        /// <summary>Whether it lost cells it named; and how it read before any change that came after it.</summary>
        public bool Lost;
        public string Before => FormulaWriter.Write(former, home.Row, home.Column);
    }

    /// <summary>What has a content that changes: a cell, or a defined name (in capitals) with the sheet it belongs to.</summary>
    public sealed record Holder(Spot? Cell, Worksheet? Owner, string Name)
    {
        public static Holder Of(Loss loss) => loss.At is { } at ? new(at, null, "") : Of(loss.Reference.Sheet, loss.Reference.Name!);
        public static Holder Of(Worksheet? owner, string name) => new(null, owner, name.ToUpperInvariant());
    }

    /// <summary>What a cell or a name held, before a change or after it.</summary>
    public sealed record Content(CellValue Value)
    {
        public Strings.RichText? Rich { get; init; }

        /// <summary>The formula as the log writes it, and read into its parts where it can be.</summary>
        public string? Formula { get; init; }
        public Written? Parts { get; init; }
        public RangeRef? Fills { get; init; }

        public static readonly Content Nothing = new(CellValue.Empty);
    }

    /// <summary>
    /// A reference the change took cells from: the cell whose formula has it (null for a defined name's), and where it lost only
    /// an edge of them, what it names since.
    /// </summary>
    public sealed record Loss(LostReference Reference, Spot? At, Spot? Left);

    /// <summary>A reference of a formula of the history itself that a change took cells from. No log tells of those.</summary>
    public sealed record Debt(LostReference Reference, Written To);

    /// <summary>A change.</summary>
    public sealed class Entry(ChangeLog.Record record, TrackedChangeKind kind)
    {
        public readonly ChangeLog.Record Record = record;
        public readonly TrackedChangeKind Kind = kind;

        /// <summary>The sheet; null where the workbook has none of the number the log gives.</summary>
        public Worksheet? Sheet;

        /// <summary>The cells; for cells that were moved, where they went and where they came from.</summary>
        public List<Spot> Spots = [];
        public Spot? From;

        public Content Old = Content.Nothing, New = Content.Nothing;

        /// <summary>The names of a sheet, or a defined name with the sheet it belongs to.</summary>
        public string Name = "", OldName = "";
        public Worksheet? Owner;

        /// <summary>The references of the workbook the change took cells from, in the order of the log, and those of the history.</summary>
        public List<Loss> Lost = [];
        public List<Debt> Debts = [];

        /// <summary>The later changes made in its lines or cells: they have to go before it can.</summary>
        public List<Entry>? Within;

        /// <summary>The lines it put in or took out, as the log names them.</summary>
        public RangeRef Lines;

        /// <summary>The places that lost a part of theirs to the lines it took out, with what they were before it.</summary>
        public List<(Spot Spot, RangeRef Before)>? Cut;

        /// <summary>The changes this one won against or takes back: it is the one that stands.</summary>
        public List<int> Losing = [];

        /// <summary>Whether a save says that it was accepted, or that it took another one back.</summary>
        public bool Reviewed;

        /// <summary>Its place among the changes, how many edits had moved cells when it was made (with those taken back since: <see cref="Behind"/>), and the names the sheets had then.</summary>
        public int Index, Since, Behind;
        public IReadOnlyDictionary<string, Worksheet> SheetNames = Nobody;
        static readonly Dictionary<string, Worksheet> Nobody = [];

        /// <summary>Whether Excel lists the change.</summary>
        public bool Listed => Kind < TrackedChangeKind.Format && Record.Id > 0;
    }

    readonly Workbook book;

    /// <summary>Whether the places cells were moved from and to stay where they are when the cells there are moved.</summary>
    readonly bool still;

    /// <summary>The log the changes are read from.</summary>
    public readonly ChangeLog Log;

    /// <summary>The changes in the order they were made.</summary>
    public readonly List<Entry> Entries = [];

    /// <summary>The numbers of the changes that are out: taken back, or lost to another one.</summary>
    public readonly HashSet<int> Settled = [];

    /// <summary>The sheets by the numbers the logs give them.</summary>
    public readonly Dictionary<int, Worksheet> Sheets;

    /// <summary>
    /// The work of following places a history is given, in nanoseconds or so: a history made to keep the engine busy, of millions of
    /// cells and as many rows put in, has its places as they were from there on.
    /// </summary>
    const long Most = 2_000_000_000;

    long work;

    /// <summary>Counts work, that of taking changes back among it; false once it was too much.</summary>
    public bool Spend(long more)
    {
        work += more;
        return Followed;
    }

    /// <summary>Taking changes back is given as much work again as reading them.</summary>
    public void Renew() => work = 0;

    readonly Dictionary<Worksheet, List<Spot>> spots = [];
    readonly List<Written> formulas = [];

    /// <summary>The places of the changed cells by where they are, made anew once cells were moved: all changes of a cell have one place.</summary>
    Dictionary<(Worksheet Sheet, CellRef Cell), Spot>? cells;

    /// <summary>The changes others may have been made in, with the lines they put in or took out, or where they moved cells from and to.</summary>
    readonly List<(Entry Entry, Spot Spot)> grounds = [];

    /// <summary>
    /// The references that are not given back yet though the change is taken back that took their cells: their formula was gone itself or is not
    /// what its cell holds, or other changes had taken what was left of the cells.
    /// </summary>
    public readonly List<(Entry Entry, Loss Loss)> Waiting = [];

    /// <summary>The same of the history's own formulas.</summary>
    readonly List<(Entry Entry, Debt Debt)> owed = [];

    /// <summary>The changes by their numbers.</summary>
    readonly Dictionary<int, Entry> numbers = [];

    /// <summary>The changes of each cell and of each defined name, and the new names of each sheet.</summary>
    readonly Dictionary<Holder, List<Entry>> changes = [];

    /// <summary>The references of cells and names that lost all their cells, of which it is known where in the formula they stand.</summary>
    readonly Dictionary<Holder, List<(Entry Entry, Loss Loss)>> losses = [];

    /// <summary>The formulas of the history that cells and names hold again, a change of them having been taken back.</summary>
    readonly Dictionary<Holder, Written> shown = [];

    /// <summary>
    /// The places of the lines that are out, from the top or the left of each sheet: rows 4 to 6 that were taken out one by one are all at
    /// row 4, and one that comes back goes behind those that were before it.
    /// </summary>
    readonly Dictionary<(Worksheet Sheet, bool Rows), List<Spot>> gaps = [];

    /// <summary>The names the sheets had when the change that is read was made: a new list for each that was renamed.</summary>
    Dictionary<string, Worksheet> named = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The names the sheets had when each log was saved. All of a log calls them so (measured): a formula that was typed before its sheet More
    /// was renamed stands there with the new name, though the log tells of that later.
    /// </summary>
    readonly Dictionary<ChangeLog.Save, Dictionary<string, Worksheet>> saved = new(ReferenceEqualityComparer.Instance);

    /// <summary>An edit that moved cells, with the numbers of its change and of the one it takes back.</summary>
    sealed record Step(CellEdit Edit, int By, int Undone);

    /// <summary>The edits that moved cells, in their order; one that was taken back right after it is none.</summary>
    readonly List<Step> steps = [];

    /// <summary>All of them, for a history whose cells are followed as spreadsheets do.</summary>
    readonly List<Step> every = [];

    /// <param name="since">What was changed since the last change of the log that moved cells or sheets.</param>
    /// <param name="still">Whether the places cells were moved from and to stay as they are where the cells are moved on, as spreadsheets have it.</param>
    public ChangeHistory(Workbook book, ChangeLog log, Dictionary<int, Worksheet> sheets, IReadOnlyList<SharedEdit> since, bool still = false)
    {
        this.still = still;
        (this.book, Log, Sheets) = (book, log, sheets);
        var reviewed = log.Saves.SelectMany(s => s.Reviewed).ToHashSet();
        var records = log.Records.ToList();

        // The names the sheets had at first: those they have, with what was renamed since and what the history renamed taken back.
        var names = sheets.Values.Distinct().ToDictionary(s => s, s => since.OfType<SheetNamed>().FirstOrDefault(e => ReferenceEquals(e.Sheet, s))?.Old ?? s.Name);
        for (var i = records.Count - 1; i >= 0; i--)
        {
            if (records[i].Name == "rsnm" && sheets.TryGetValue(records[i].SheetId, out var sheet))
                names[sheet] = SheetName((string?)records[i].Element.Attribute("oldName"));
        }
        foreach (var (sheet, name) in names)
            named.TryAdd(name, sheet);
        var then = named;
        foreach (var record in records)
        {
            if (record.Name == "rsnm" && sheets.TryGetValue(record.SheetId, out var sheet))
                then = Renamed(then, SheetName((string?)record.Element.Attribute("oldName")), SheetName((string?)record.Element.Attribute("newName")), sheet);
            saved[record.Save] = then;
        }

        for (var i = 0; i < records.Count; i++)
        {
            // What a change takes back is named by the record behind it.
            var undone = records[i].Undoes && i + 1 < records.Count && records[i + 1] is { Name: "rcft" } next && next.Save == records[i].Save ? next.Id : 0;
            if (Add(records[i], undone) is { } entry)
                entry.Reviewed = reviewed.Contains(records[i].Id);
        }
        var number = 0;
        foreach (var edit in since.OfType<CellsEdited>())
            Carry(edit.Edit, --number, 0, null);
    }

    /// <summary>A sheet's name in a log, which stands behind the file's: "[Book1.xlsx]Data".</summary>
    static string SheetName(string? text) => text == null ? "" : text.StartsWith('[') && text.LastIndexOf(']') is > 0 and var at ? XName(text[(at + 1)..]) : XName(text);

    static string XName(string text) => Strings.XString.Decode(text);

    static Dictionary<string, Worksheet> Renamed(Dictionary<string, Worksheet> names, string before, string after, Worksheet sheet)
    {
        var now = new Dictionary<string, Worksheet>(names, StringComparer.OrdinalIgnoreCase);
        now.Remove(before);
        now[after] = sheet;
        return now;
    }

    /// <summary>Takes in a change that came after all others: what it moves carries the places and formulas of the others along. Null for a record that is no change.</summary>
    /// <param name="undone">The number of the change it takes back, 0 for one that was made by itself.</param>
    public Entry? Add(ChangeLog.Record record, int undone)
    {
        var entry = Read(record, undone);
        if (entry == null)
            return null;
        (entry.Index, entry.Since, entry.Behind, entry.SheetNames) = (Entries.Count, steps.Count, every.Count, named);
        Entries.Add(entry);
        numbers.TryAdd(record.Id, entry);
        if (Changed(entry) is { } holder)
        {
            if (!changes.TryGetValue(holder, out var list))
                changes[holder] = list = [];
            list.Add(entry);
            // What the change it takes back had found is there again.
            Show(holder, undone != 0 && numbers.GetValueOrDefault(undone) is { } back && Changed(back) == holder ? back.Old.Parts : null);
        }
        return entry;
    }

    /// <summary>The cell or the defined name a change gave another content, or the sheet it gave another name.</summary>
    static Holder? Changed(Entry entry) => entry.Kind switch
    {
        TrackedChangeKind.Cell when entry.Spots.Count > 0 => new Holder(entry.Spots[0], null, ""),
        TrackedChangeKind.Name => Holder.Of(entry.Owner, entry.Name),
        TrackedChangeKind.SheetRenamed when entry.Sheet != null => new Holder(null, entry.Sheet, ""),
        _ => null,
    };

    /// <summary>
    /// The changes after a place among all that have to go before another one can: those of the same cell, sheet or name, those that took its
    /// cells away, and those that were made in lines it put in or in cells it had moved away. In no order, and some twice.
    /// </summary>
    public IEnumerable<Entry> Needing(Entry entry, int after)
    {
        foreach (var later in entry.Within ?? [])
            yield return later;
        foreach (var spot in entry.Spots)
        {
            if (spot.Taken > 0 && numbers.GetValueOrDefault(spot.Taken) is { } taker)
                yield return taker;
        }
        if (entry.From is { Taken: > 0 } from && numbers.GetValueOrDefault(from.Taken) is { } other)
            yield return other;
        if (Changed(entry) is not { } holder || !changes.TryGetValue(holder, out var list))
            yield break;
        for (var i = Behind(list, after); i < list.Count; i++)
            yield return list[i];
    }

    /// <summary>Where in a list the changes begin that came after a place among all.</summary>
    static int Behind(List<Entry> list, int place)
    {
        var (low, high) = (0, list.Count);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (list[middle].Index <= place)
                low = middle + 1;
            else
                high = middle;
        }
        return low;
    }

    /// <summary>The references that lost all their cells of which it is known where they stand in the formula of a cell or a name, each with the change that took them.</summary>
    public IReadOnlyList<(Entry Entry, Loss Loss)> Lost(Holder holder) => losses.TryGetValue(holder, out var list) ? list : [];

    /// <summary>Notes which formula of the history a cell or a name holds; null where it holds none of them.</summary>
    void Show(Holder holder, Written? formula)
    {
        if (shown.Remove(holder, out var before))
            before.In = null;
        if (formula == null)
            return;
        shown[holder] = formula;
        formula.In = holder;
    }

    Entry? Read(ChangeLog.Record record, int undone)
    {
        var element = record.Element;
        var main = element.Name.Namespace;
        var sheet = Sheets.GetValueOrDefault(record.SheetId);
        switch (record.Name)
        {
            case "rcc":
            {
                var (before, after) = (LoggedCell.Read(element.Element(main + "oc"), book), LoggedCell.Read(element.Element(main + "nc"), book));
                if ((after ?? before) is not { } either)
                    return null;
                var entry = new Entry(record, TrackedChangeKind.Cell) { Sheet = sheet };
                if (sheet != null)
                {
                    entry.Spots.Add(CellAt(sheet, either.Cell));
                    Ground(entry, sheet, new RangeRef(either.Cell));
                }
                (entry.Old, entry.New) = (Cell(before, entry), Cell(after, entry));
                return entry;
            }
            case "rrc" when RangeRef.TryParse((string?)element.Attribute("ref"), out var lines) && (string?)element.Attribute("action") is { } action:
            {
                var rows = action.EndsWith("Row", StringComparison.Ordinal);
                var insert = action.StartsWith("insert", StringComparison.Ordinal);
                var entry = new Entry(record, rows ? insert ? TrackedChangeKind.RowsInserted : TrackedChangeKind.RowsDeleted : insert ? TrackedChangeKind.ColumnsInserted : TrackedChangeKind.ColumnsDeleted) { Sheet = sheet };
                if (sheet == null)
                    return entry;
                lines = rows ? new RangeRef(lines.Row, 0, lines.LastRow, Grid.Columns - 1) : new RangeRef(0, lines.Column, Grid.Rows - 1, lines.LastColumn);
                entry.Lines = lines;
                var edit = Lines(sheet, rows, insert, lines);
                var gap = insert ? -1 : GapBehind(sheet, rows, rows ? lines.Row : lines.Column);
                if (!insert)
                    Ground(entry, sheet, lines);
                entry.Cut = Carry(edit, record.Id, undone, entry.Debts);
                if (insert)
                    Ground(entry, sheet, lines);
                else
                    Losses(entry, edit, sheet);
                Wait(undone);
                entry.Spots.Add(Place(record, undone, sheet, lines));
                // Lines that were taken out have the place they had: it follows later changes as though they were there.
                if (!insert)
                {
                    (entry.Spots[0].Taken, entry.Spots[0].ByRows) = (record.Id, rows);
                    // Those a rejection takes out never come back, and their places do not follow all that the others do.
                    if (undone == 0)
                    {
                        if (!gaps.TryGetValue((sheet, rows), out var list))
                            gaps[(sheet, rows)] = list = [];
                        list.Insert(Math.Min(gap, list.Count), entry.Spots[0]);
                        work += list.Count;
                    }
                }
                if (undone == 0)
                    grounds.Add((entry, entry.Spots[0]));
                return entry;
            }
            case "rm" when RangeRef.TryParse((string?)element.Attribute("source"), out var source) && RangeRef.TryParse((string?)element.Attribute("destination"), out var destination):
            {
                var from = Sheets.GetValueOrDefault(ChangeLog.Number(element, "sourceSheetId"), sheet!);
                var entry = new Entry(record, TrackedChangeKind.CellsMoved) { Sheet = sheet };
                if (sheet == null || from == null || destination.Row + source.Rows > Grid.Rows || destination.Column + source.Columns > Grid.Columns)
                    return entry;
                var move = new BlockMove(from, source, sheet, destination.First);
                Ground(entry, from, source);
                Ground(entry, sheet, move.Destination);
                entry.Cut = Carry(move, record.Id, undone, entry.Debts);
                Losses(entry, move, sheet);
                Wait(undone);
                entry.Spots.Add(Place(record, undone, sheet, move.Destination));
                entry.From = Place(record, undone, from, source);
                entry.Spots[0].Still = entry.From.Still = still;
                if (undone == 0)
                {
                    grounds.Add((entry, entry.From));
                    grounds.Add((entry, entry.Spots[0]));
                }
                return entry;
            }
            case "ris":
                return new Entry(record, TrackedChangeKind.SheetAdded) { Sheet = sheet, Name = SheetName((string?)element.Attribute("name")) };
            case "rsnm":
            {
                var entry = new Entry(record, TrackedChangeKind.SheetRenamed) { Sheet = sheet, OldName = SheetName((string?)element.Attribute("oldName")), Name = SheetName((string?)element.Attribute("newName")) };
                if (sheet != null)
                    named = Renamed(named, entry.OldName, entry.Name, sheet);
                return entry;
            }
            // What a view of the workbook keeps in names of its own is no change of anybody's.
            case "rdn" when !ChangeLog.Flag(element, "customView"):
            {
                var entry = new Entry(record, TrackedChangeKind.Name) { Name = XName((string?)element.Attribute("name") ?? ""), Owner = Sheets.GetValueOrDefault(ChangeLog.Number(element, "localSheetId")) };
                (entry.Old, entry.New) = (Formula(element.Element(main + "oldFormula")?.Value, default, null, record.Save), Formula(element.Element(main + "formula")?.Value, default, null, record.Save));
                return entry;
            }
            case "rcmt" when CellRef.TryParse((string?)element.Attribute("cell"), out var cell):
            {
                var entry = new Entry(record, TrackedChangeKind.Note) { Sheet = sheet };
                if (sheet != null)
                    entry.Spots.Add(Place(record, undone, sheet, new RangeRef(cell)));
                return entry;
            }
            case "rfmt" or "raf" when RangeRef.TryParseList((string?)element.Attribute(record.Name == "rfmt" ? "sqref" : "ref") ?? "", out var areas):
            {
                var entry = new Entry(record, TrackedChangeKind.Format) { Sheet = sheet };
                if (sheet != null)
                    entry.Spots.AddRange(areas.Select(a => Place(record, undone, sheet, a)));
                return entry;
            }
            // A conflict stands behind the change that was kept and names the one that was not.
            case "rcft" when Entries.Count > 0:
                Entries[^1].Losing.Add(record.Id);
                Settled.Add(record.Id);
                return null;
            default:
                return null;
        }
    }

    /// <summary>Has the formulas of the history name a sheet as it is called now, once it was renamed in the workbook.</summary>
    public void Renamed(string before, Worksheet sheet)
    {
        var names = new SheetsNow(new Dictionary<string, Worksheet>(StringComparer.OrdinalIgnoreCase) { [before] = sheet }, null);
        foreach (var written in formulas)
            written.Parts = names.Of(written.Parts);
    }

    /// <summary>Has the formulas in the record of a change call the sheets by the names they have now.</summary>
    public static void Rename(Entry entry)
    {
        var names = new SheetsNow(entry.SheetNames, null);
        foreach (var element in entry.Record.Element.Descendants().Where(e => e.Name.LocalName is "f" or "formula" or "oldFormula"))
        {
            if (FormulaParser.TryParse(XName(element.Value), 0, 0) is { } parts && names.Of(parts) is var now && !ReferenceEquals(now, parts))
                element.Value = Strings.XString.Encode(FormulaWriter.Write(now, 0, 0));
        }
    }

    /// <summary>The references a log says an edit took cells from; those it did not take any from are left out.</summary>
    /// <param name="of">The sheet of the cells that were taken.</param>
    void Losses(Entry entry, CellEdit edit, Worksheet of)
    {
        foreach (var element in entry.Record.Element.Elements(entry.Record.Element.Name.Namespace + "undo"))
        {
            if (LostReference.Read(element, Sheets) is not { } lost || LostReference.Takes(edit, of, lost.Area, lost.Written.Kind == RefKind.Cell) is not { } whole)
                continue;
            Spot? at = null;
            if (lost.Name == null)
            {
                var (sheet, row, column) = (lost.Sheet!, lost.Cell.Row, lost.Cell.Column);
                if (!edit.Place(ref sheet, ref row, ref column))
                    continue;
                at = CellAt(sheet, new CellRef(row, column));
            }
            var (left, area) = (of, lost.Area);
            if (!whole)
                _ = edit.Map(ref left, ref area, false);
            var loss = new Loss(lost, at, whole ? null : Follow(0, 0, left, area));
            entry.Lost.Add(loss);
            if (!whole || lost.Token < 0)
                continue;
            var holder = Holder.Of(loss);
            if (!losses.TryGetValue(holder, out var list))
                losses[holder] = list = [];
            list.Add((entry, loss));
        }
    }

    /// <summary>Keeps the references a change that is taken back does not give back by itself.</summary>
    void Wait(int undone)
    {
        if (undone == 0 || numbers.GetValueOrDefault(undone) is not { } entry)
            return;
        Waiting.AddRange(entry.Lost.Where(l => Waits(entry, l)).Select(l => (entry, l)));
        owed.AddRange(entry.Debts.Select(d => (entry, d)));
        entry.Debts = [];
        if (entry.Sheet is { } sheet && (entry.Kind is TrackedChangeKind.ColumnsDeleted or TrackedChangeKind.CellsMoved && gaps.GetValueOrDefault((sheet, true)) is { Count: > 0 }
            || entry.Kind is TrackedChangeKind.RowsDeleted or TrackedChangeKind.CellsMoved && gaps.GetValueOrDefault((sheet, false)) is { Count: > 0 }))
            crossed.Add(entry);
    }

    /// <summary>Whether a reference cannot be given back as soon as the change is taken back that took its cells.</summary>
    public bool Waits(Entry entry, Loss loss) => loss.At is { Gone: true } || loss.Left is { Gone: true } || !Holds(entry, loss, out _);

    /// <summary>
    /// Whether the workbook holds the formula still a change took a reference from; else what the next change of its cell found there, or what
    /// came back with a line. That is null where it was no formula.
    /// </summary>
    public bool Holds(Entry entry, Loss loss, out Written? written)
    {
        var holder = Holder.Of(loss);
        if (changes.TryGetValue(holder, out var list) && Behind(list, entry.Index) is var next && next < list.Count)
        {
            written = list[next].Old.Parts;
            return false;
        }
        return !shown.TryGetValue(holder, out written);
    }

    /// <summary>
    /// Gives the formulas of the history their references again that changes had taken which are taken back since: the old content of a cell
    /// that was cleared after the row was taken out which it names, those of cells that came back with their row before the one they name.
    /// </summary>
    /// <returns>Those the workbook holds now, each with how it read there before.</returns>
    public List<(Written Formula, string Before)> GiveBack()
    {
        var given = new List<(Written, string)>();
        for (var more = owed.Count > 0; more && Followed;)
        {
            var settled = new HashSet<(Entry, Debt)>();
            foreach (var group in owed.GroupBy(o => (o.Entry, o.Debt.To)))
            {
                var ((entry, formula), before) = (group.Key, group.Key.To.Text);
                var operands = FormulaOperands.Of(formula.Parts);
                Spend(1_000 + operands.Count * 100L);
                var made = new Dictionary<Node, Node>(ReferenceEqualityComparer.Instance);
                foreach (var debt in group)
                {
                    var (lost, node) = (debt.Debt.Reference, operands[debt.Debt.Reference.Operand].Node);
                    // The edge of an area comes back once the rest of it is there.
                    if (!lost.Whole && node is ErrorNode)
                        continue;
                    var waits = false;
                    if (lost.Whole == node is ErrorNode && Given(entry, lost, node, formula.At?.Sheet, formula.Home, out waits) is { } reference)
                        made[node] = reference;
                    else if (waits)
                        continue;
                    settled.Add(debt);
                    if (lost.Whole)
                        formula.Open.Remove(lost.Operand);
                }
                if (made.Count == 0)
                    continue;
                formula.Parts = new ExchangedOperands(made).Of(formula.Parts);
                if (formula.In != null)
                    given.Add((formula, before));
            }
            owed.RemoveAll(settled.Contains);
            more = settled.Count > 0 && owed.Count > 0;
        }
        return given;
    }

    /// <summary>A reference with the cells again that a change had taken from it, now that this is taken back; null where nothing is to be given.</summary>
    /// <param name="node">The reference as it is, or the error in its place.</param>
    /// <param name="sheet">The sheet of the formula; null for a defined name's.</param>
    /// <param name="waits">Whether it has to wait for rows or columns that another change has out.</param>
    public RefNode? Given(Entry entry, LostReference lost, Node node, Worksheet? sheet, CellRef home, out bool waits)
    {
        var there = node as RefNode;
        var now = there?.Resolve(home.Row, home.Column);
        if (Wanted(entry, lost.Area, now, out waits) is not { } wanted || wanted == now)
            return null;
        var of = lost.On ?? (entry.Kind == TrackedChangeKind.CellsMoved ? entry.Spots[0].Sheet : entry.Sheet!);
        var prefix = there != null ? there.Sheet : lost.Prefixed || lost.On != null && !ReferenceEquals(of, sheet) ? ReferenceRewriter.Prefix(of) : null;
        return lost.For(wanted, prefix, node.Space, home.Row, home.Column);
    }

    /// <summary>How many of the lines that are out were before one that is there.</summary>
    int GapBehind(Worksheet sheet, bool rows, int line)
    {
        if (!gaps.TryGetValue((sheet, rows), out var list))
            return 0;
        var (low, high) = (0, list.Count);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if ((rows ? list[middle].Area.Row : list[middle].Area.Column) <= line)
                low = middle + 1;
            else
                high = middle;
        }
        return low;
    }

    /// <summary>The change that took out the line right before that of another one, where both are at the same place now.</summary>
    public Entry? Ahead(Entry entry)
    {
        var rows = entry.Kind == TrackedChangeKind.RowsDeleted;
        if (entry.Sheet == null || entry.Spots.Count == 0 || !gaps.TryGetValue((entry.Sheet, rows), out var list) || list.IndexOf(entry.Spots[0]) is not (> 0 and var at))
            return null;
        work += list.Count;
        var (one, before) = (list[at].Area, list[at - 1]);
        return (rows ? before.Area.Row == one.Row : before.Area.Column == one.Column) ? numbers.GetValueOrDefault(before.Owner) : null;
    }

    /// <summary>Takes a line that comes back from those that are out; those that were right before it, whose places stay where they are.</summary>
    List<(Spot Spot, RangeRef Area)>? Back(LineEdit edit, int undone)
    {
        if (!gaps.TryGetValue((edit.Sheet, edit.Rows), out var list) || list.FindIndex(s => s.Owner == undone) is var at && at < 0)
            return null;
        work += list.Count;
        var place = list[at].Area;
        list.RemoveAt(at);
        List<(Spot, RangeRef)>? before = null;
        while (--at >= 0 && (edit.Rows ? list[at].Area.Row == place.Row : list[at].Area.Column == place.Column))
            (before ??= []).Add((list[at], list[at].Area));
        return before;
    }

    /// <summary>The edit that puts lines in or takes them out.</summary>
    public static LineEdit Lines(Worksheet sheet, bool rows, bool insert, RangeRef lines, bool plain = false) =>
        rows ? new LineEdit(sheet, true, insert, lines.Row, lines.Rows, 0, Grid.Columns - 1) { Plain = plain } : new LineEdit(sheet, false, insert, lines.Column, lines.Columns, 0, Grid.Rows - 1) { Plain = plain };

    /// <summary>The lines an edit puts in or takes out.</summary>
    public static RangeRef Area(LineEdit edit) => edit.Rows ? new RangeRef(edit.At, 0, edit.Last, Grid.Columns - 1) : new RangeRef(0, edit.At, Grid.Rows - 1, edit.Last);

    Spot Place(ChangeLog.Record record, int undone, Worksheet sheet, RangeRef area) => Follow(record.Id, undone, sheet, area);

    /// <summary>The place of a cell: that of an earlier change of it, where it is there still.</summary>
    Spot CellAt(Worksheet sheet, CellRef cell)
    {
        if (cells == null)
        {
            cells = [];
            foreach (var entry in Entries)
            {
                if (entry.Kind == TrackedChangeKind.Cell && entry.Spots is [{ Gone: false } spot])
                    cells[(spot.Sheet, spot.Area.First)] = spot;
                foreach (var loss in entry.Lost)
                {
                    if (loss.At is { Gone: false } at)
                        cells[(at.Sheet, at.Area.First)] = at;
                }
            }
            work += Entries.Count * 30L;
        }
        if (!cells.TryGetValue((sheet, cell), out var place))
            cells[(sheet, cell)] = place = Follow(0, 0, sheet, new RangeRef(cell));
        return place;
    }

    /// <summary>
    /// Keeps which earlier changes one is made in; Excel does not take those back while this one stands (measured). Of rows and columns
    /// that were put in these are changes of a cell of theirs, others put in between them, some of them taken out, cells moved
    /// out of them or into them. Of cells that were moved they are changes of a cell they left (not of one where they went), and rows
    /// and columns that part them or take some of them, where they were or where they went, and cells moved on or moved to either. Of
    /// rows and columns that were taken out they are cells moved that lay on both sides of them.
    /// </summary>
    /// <param name="area">The cells it is made in: with rows and columns put in as they are after it, with others as they were before it.</param>
    void Ground(Entry entry, Worksheet sheet, RangeRef area)
    {
        if (!Spend(grounds.Count * 5L))
            return;
        foreach (var (ground, spot) in grounds)
        {
            // Cells whose rows are out are still in their columns.
            if (spot.Gone && (Rows(entry) is not { } rows || rows == spot.ByRows) || !ReferenceEquals(spot.Sheet, sheet) || !spot.Area.Intersects(area) || ground.Within?[^1] == entry)
                continue;
            var moved = ground.Kind == TrackedChangeKind.CellsMoved;
            var on = entry.Kind switch
            {
                _ when ground.Kind == TrackedChangeKind.RowsDeleted => entry.Kind == TrackedChangeKind.CellsMoved && area.Row < spot.Area.Row,
                _ when ground.Kind == TrackedChangeKind.ColumnsDeleted => entry.Kind == TrackedChangeKind.CellsMoved && area.Column < spot.Area.Column,
                TrackedChangeKind.Cell => !moved || ReferenceEquals(spot, ground.From),
                TrackedChangeKind.RowsInserted => moved ? area.Row > spot.Area.Row && area.LastRow < spot.Area.LastRow : ground.Kind == entry.Kind && spot.Area.Contains(area),
                TrackedChangeKind.ColumnsInserted => moved ? area.Column > spot.Area.Column && area.LastColumn < spot.Area.LastColumn : ground.Kind == entry.Kind && spot.Area.Contains(area),
                TrackedChangeKind.RowsDeleted => moved || ground.Kind == TrackedChangeKind.RowsInserted,
                TrackedChangeKind.ColumnsDeleted => moved || ground.Kind == TrackedChangeKind.ColumnsInserted,
                _ => true,
            };
            if (on)
            {
                (ground.Within ??= []).Add(entry);
                work += 100;
            }
        }
    }

    /// <summary>Has a place carried along by all that comes after now.</summary>
    /// <param name="owner">The change it is the place of; 0 for any cells of the sheet.</param>
    Spot Follow(int owner, int undone, Worksheet sheet, RangeRef area)
    {
        var spot = new Spot(owner, undone, sheet, area);
        if (!spots.TryGetValue(sheet, out var list))
            spots[sheet] = list = [];
        list.Add(spot);
        return spot;
    }

    Content Cell(LoggedCell? cell, Entry entry)
    {
        if (cell == null)
            return Content.Nothing;
        if (cell.Formula == null)
            return new Content(cell.Value) { Rich = cell.Rich };
        return Formula(cell.Formula, cell.Cell, entry.Spots.FirstOrDefault(), entry.Record.Save) with { Fills = cell.Fills };
    }

    Content Formula(string? text, CellRef home, Spot? at, ChangeLog.Save save)
    {
        if (text == null)
            return Content.Nothing;
        Written? written = null;
        if (FormulaParser.TryParse(text, home.Row, home.Column) is { } parts)
        {
            written = new Written(new SheetsNow(named, saved.GetValueOrDefault(save)).Of(parts), home, at);
            formulas.Add(written);
        }
        return new Content(CellValue.Empty) { Formula = text, Parts = written };
    }

    /// <summary>
    /// Carries every place and formula read so far through an edit that came after them. Measured of Excel's list
    /// (questions/history): a place whose cells are taken out waits where it was and counts again once a rejection puts
    /// them back; a rejection that takes lines out, or moves cells back, loses no place, and leaves the change it takes back
    /// where it was.
    /// </summary>
    /// <param name="by">The number of the change that is the edit, negative for one that is in no log yet.</param>
    /// <param name="undone">The number of the change it takes back, 0 for one that was made by itself.</param>
    /// <param name="debts">Gets what the edit takes from the formulas.</param>
    /// <returns>The places it took a part of, or would once it is taken back, with what they were.</returns>
    List<(Spot Spot, RangeRef Before)>? Carry(CellEdit edit, int by, int undone, List<Debt>? debts)
    {
        Settle(edit, by, undone);
        cells = null;
        var stay = undone != 0 && edit is LineEdit { Insert: true } comes ? Back(comes, undone) : null;
        work += formulas.Count * 200L;
        foreach (var sheet in edit.Sheets)
            work += (spots.GetValueOrDefault(sheet)?.Count ?? 0) * 20L;
        if (!Followed)
            return null;
        var rewriter = new ReferenceRewriter(book, edit);
        foreach (var written in formulas)
            Through(written, edit, rewriter, undone == 0 ? debts : null);
        List<Spot>? moved = null, back = null;
        List<(Spot, RangeRef)>? cut = null;
        foreach (var sheet in edit.Sheets)
        {
            if (!spots.TryGetValue(sheet, out var list))
                continue;
            var kept = 0;
            for (var i = 0; i < list.Count; i++)
            {
                var (spot, before) = (list[i], list[i].Area);
                var waited = spot.Taken != 0 && spot.Owed != null;
                var here = Carried(spot, edit, by, undone);
                if (waited && spot.Taken == 0)
                    (back ??= []).Add(spot);
                if (here)
                    list[kept++] = spot;
                else
                    (moved ??= []).Add(spot);
                // Cells that are moved back onto a part of a place would take that away though they had left it as it was.
                if (edit is LineEdit { Insert: false } or BlockMove && (spot.Area.Rows, spot.Area.Columns) != (before.Rows, before.Columns)
                    || edit is BlockMove && undone == 0 && LostReference.Takes(edit, sheet, before, before.IsSingleCell) == false)
                    (cut ??= []).Add((spot, before));
            }
            list.RemoveRange(kept, list.Count - kept);
        }
        foreach (var spot in moved ?? [])
        {
            if (!spots.TryGetValue(spot.Sheet, out var list))
                spots[spot.Sheet] = list = [];
            list.Add(spot);
        }
        foreach (var (spot, area) in stay ?? [])
            spot.Area = area;
        // Lines and cells that come back are a part again of what they were a part of.
        if (undone != 0 && edit is LineEdit { Insert: true } or BlockMove && numbers.GetValueOrDefault(undone) is { Cut: { } cuts } deletion)
        {
            foreach (var (spot, before) in cuts)
            {
                // One of which the rest is out as well by now gets them when that comes back.
                if (spot.Gone)
                    (spot.Owed ??= []).Add((deletion, before));
                else if (Wanted(deletion, before, spot.Area, out _) is { } whole)
                    spot.Area = whole;
            }
        }
        foreach (var spot in back ?? [])
        {
            foreach (var (taker, before) in spot.Owed!)
            {
                if (Wanted(taker, before, spot.Area, out _) is { } whole)
                    spot.Area = whole;
            }
            spot.Owed = null;
        }
        return cut;
    }

    /// <summary>Carries a formula through an edit.</summary>
    /// <param name="debts">Gets the references the edit takes cells from, those as well that only grow smaller inside; null where it is not to be kept.</param>
    void Through(Written written, CellEdit edit, ReferenceRewriter rewriter, List<Debt>? debts)
    {
        var (parts, home, holder) = (written.Parts, written.Home, written.At?.Sheet);
        ParsedFormula? now;
        if (written.At is not { } at)
            now = rewriter.Name(parts);
        else
        {
            // Its cell may go to another sheet; the formula of one that is taken out reads on as it did.
            var (sheet, row, column) = (at.Sheet, at.Area.Row, at.Area.Column);
            if (at.Gone || !edit.Place(ref sheet, ref row, ref column))
                sheet = at.Sheet;
            now = rewriter.Cell(parts, at.Sheet, home.Row, home.Column, sheet, home.Row, home.Column);
        }
        if (now == null)
            return;
        written.Parts = now;
        if (debts == null || edit is LineEdit { Insert: true })
            return;
        var lost = new List<LostReference>();
        LostReference.Of(book, edit, parts, holder, home, written.At == null ? "" : null, lost, inside: true);
        written.Lost |= lost.Count > 0;
        debts.AddRange(lost.Select(l => new Debt(l, written)));
        written.Open.AddRange(lost.Where(l => l.Whole).Select(l => l.Operand));
        work += 200;
    }

    /// <summary>Whether every place could be followed: a history too long for it shows places as they were, and none of its changes can be rejected.</summary>
    public bool Followed => work <= Most;

    /// <summary>Keeps an edit for what is asked of it later. One that takes back the last of them leaves nothing: what was read before that one reads on as if there had been neither.</summary>
    void Settle(CellEdit edit, int by, int undone)
    {
        if (still)
            every.Add(new Step(edit, by, undone));
        if (undone != 0 && steps.Count > 0 && steps[^1] is { } last && last.By == undone)
        {
            switch (last.Edit, edit)
            {
                case (LineEdit { Insert: false } gone, LineEdit { Insert: true } back) when ReferenceEquals(gone.Sheet, back.Sheet) && gone.Rows == back.Rows && gone.At == back.At && gone.Count == back.Count:
                case (BlockMove there, BlockMove home) when ReferenceEquals(there.Sheet, home.Target) && ReferenceEquals(there.Target, home.Sheet) && there.Block == home.Destination && there.Destination == home.Block:
                    steps.RemoveAt(steps.Count - 1);
                    return;
                // Lines that were put in are taken out one by one.
                case (LineEdit { Insert: true } put, LineEdit { Insert: false } taken) when ReferenceEquals(put.Sheet, taken.Sheet) && put.Rows == taken.Rows && taken.At >= put.At && taken.Last <= put.Last:
                    steps.RemoveAt(steps.Count - 1);
                    if (taken.Count < put.Count)
                        steps.Add(last with { Edit = new LineEdit(put.Sheet, put.Rows, true, put.At, put.Count - taken.Count, put.BandFirst, put.BandLast) });
                    return;
            }
        }
        steps.Add(new Step(edit, by, undone));
    }

    /// <summary>A cell a change took away.</summary>
    /// <param name="Cell">Where it goes when the change is taken back.</param>
    /// <param name="Held">What it held; null where it had a format alone.</param>
    /// <param name="Look">What its format had that others have not.</param>
    /// <param name="From">The change.</param>
    /// <param name="Formula">Its formula, which is one of the history's from now on.</param>
    public sealed record Kept(CellRef Cell, LoggedCell? Held, System.Xml.Linq.XElement? Look, Entry From, Written? Formula = null);

    /// <summary>
    /// The cells that waited for a change to be taken back, whose row or column it has out, and those it took away itself, of a line that was taken out
    /// or those that others were moved onto, with where they go then. To be asked before that is done. Those another change has out by now wait for that one.
    /// </summary>
    public List<Kept> Away(Entry entry)
    {
        var kept = new List<Kept>();
        late.Remove(entry.Record.Id, out var waiting);
        foreach (var (from, cell, held, look) in (waiting ?? []).Concat(Cells(entry)))
        {
            if (Place(from, cell, entry, out var taker) is not { } at)
            {
                if (taker != 0)
                    Wait(taker, new Late(from, cell, held, look));
                continue;
            }
            kept.Add(new Kept(at, held, look, from, Read(from, cell, held, at, entry, own: true)));
        }
        return kept;
    }

    /// <summary>The formula of a cell a change took away as it reads now.</summary>
    /// <param name="at">Where the cell is or would be now.</param>
    /// <param name="taker">What has it out.</param>
    /// <param name="own">Whether it is to read as it does after the change that took it away.</param>
    Written? Read(Entry from, CellRef cell, LoggedCell? held, CellRef at, Entry taker, bool own) => held?.Formula != null && FormulaParser.TryParse(held.Formula, cell.Row, cell.Column) is { } parts
        ? Since(new Written(new SheetsNow(from.SheetNames, saved.GetValueOrDefault(from.Record.Save)).Of(parts), cell, new Spot(0, 0, from.Sheet!, new RangeRef(at)) { Taken = taker.Record.Id, ByRows = Rows(taker) }), from, own) : null;

    /// <summary>A change that took a cell out, or covered it.</summary>
    /// <param name="At">Where the cell was then.</param>
    /// <param name="Again">Whether it was out already.</param>
    /// <param name="Back">Whether the change was taken back since.</param>
    public sealed record Taking(Entry Change, CellRef At, bool Again, bool Back = false);

    /// <summary>Where a spreadsheet says a cell is that a change names, and what took it out since.</summary>
    /// <param name="Takers">The changes that took it, the first of them first.</param>
    public sealed record Standing(Worksheet Sheet, CellRef Cell, List<Taking> Takers);

    /// <summary>
    /// The cells a change took away as they were, with where they were then and where they are now or would be. Their formulas follow what came after the
    /// change, not the change itself (measured with LibreOffice).
    /// </summary>
    public IEnumerable<(Kept Cell, CellRef Was, Standing Stands)> Gone(Entry entry)
    {
        foreach (var (from, cell, held, look) in Cells(entry))
        {
            if (held != null && Stands(entry, cell, gone: true) is { } stands)
                yield return (new Kept(stands.Cell, held, look, from, Read(from, cell, held, stands.Cell, entry, own: false)), cell, stands);
        }
    }

    /// <summary>A cell that is followed.</summary>
    sealed class Track(Worksheet sheet, Spot row, Spot column)
    {
        public Worksheet Sheet = sheet;
        public readonly Spot Row = row, Column = column;
        public List<Taking> Takers = [];
        public CellRef Cell => new(Row.Area.Row, Column.Area.Column);
        public bool Out => Takers.Exists(t => !t.Back);

        /// <summary>Notes that a change was taken back; false where it had not taken the cell.</summary>
        public bool Return(int number)
        {
            var at = Takers.FindIndex(t => !t.Back && t.Change.Record.Id == number);
            if (at >= 0)
                Takers[at] = Takers[at] with { Back = true };
            return at >= 0;
        }

        /// <summary>Its row and its column are back: cells that were moved to where they had been are behind it, not on it.</summary>
        public void Returned()
        {
            for (var i = 0; i < Takers.Count; i++)
            {
                if (Takers[i] is { Again: true, Back: false, Change.Kind: TrackedChangeKind.CellsMoved } taking)
                    Takers[i] = taking with { Back = true };
            }
        }

        public void Move(BlockMove move)
        {
            (Row.Area, Column.Area) = (Moved(Row.Area, move.Down, 0), Moved(Column.Area, 0, move.Right));
            (Row.Sheet, Column.Sheet, Sheet) = (move.Target, move.Target, move.Target);
        }

        static RangeRef Moved(RangeRef area, int down, int right) => new(area.Row + down, area.Column + right, area.LastRow + down, area.LastColumn + right);

        /// <summary>The cell going along with others that are moved away from where its row or its column was: it is not where these were any more.</summary>
        public Track Along(BlockMove move)
        {
            var track = new Track(Sheet, new Spot(0, 0, Row.Sheet, Row.Area), new Spot(0, 0, Column.Sheet, Column.Area)) { Takers = [.. Takers] };
            track.Move(move);
            return track;
        }
    }

    /// <summary>The same of the cell a change gave another content.</summary>
    public Standing? Stands(Entry entry)
    {
        var (element, main) = (entry.Record.Element, entry.Record.Element.Name.Namespace);
        return CellRef.TryParse((string?)(element.Element(main + "nc") ?? element.Element(main + "oc"))?.Attribute("r"), out var cell) ? Stands(entry, cell, gone: false) : null;
    }

    /// <summary>
    /// Follows a cell a change names as spreadsheets do (measured with LibreOffice): one whose row or column is out stands where these were, goes along with others that stand
    /// there by now where these are moved, and is covered by those that are moved there. Null for one that went with lines a rejection took out.
    /// </summary>
    /// <param name="cell">Where it was when the change was made.</param>
    /// <param name="gone">Whether the change took it out.</param>
    public Standing? Stands(Entry entry, CellRef cell, bool gone)
    {
        var after = CollectionsMarshal.AsSpan(every)[entry.Behind..];
        if (entry.Sheet == null || !Spend(after.Length * 40L))
            return null;
        var there = gone ? new Track(entry.Sheet, Strip(entry, true, cell.Row), Strip(entry, false, cell.Column)) : new Track(entry.Sheet, Strip(entry.Sheet, true, cell.Row), Strip(entry.Sheet, false, cell.Column));
        Track? along = null;
        foreach (var step in after)
        {
            var back = step.Undone != 0 && step.Undone == entry.Record.Id;
            gone &= !back;
            if (step.Edit is LineEdit edit)
            {
                if (along != null && ReferenceEquals(edit.Sheet, along.Sheet) && !Follow(along, edit, step, out _))
                    along = null;
                if (ReferenceEquals(edit.Sheet, there.Sheet))
                {
                    if (!Follow(there, edit, step, out var returned))
                        return null;
                    back |= returned;
                }
            }
            else if (step.Edit is BlockMove move && !back)
            {
                var track = along ?? there;
                var at = track.Cell;
                // One that takes a move back gives back what that had covered.
                if (step.Undone != 0 && track.Return(step.Undone))
                {
                    there.Return(step.Undone);
                    along = null;
                }
                else if (ReferenceEquals(move.Sheet, track.Sheet) && move.Block.Contains(at))
                {
                    if (gone || track.Out)
                        along = track.Along(move);
                    else
                        track.Move(move);
                }
                else if (step.Undone == 0 && ReferenceEquals(move.Target, track.Sheet) && move.Destination.Contains(at) && numbers.TryGetValue(step.By, out var taker))
                    track.Takers.Add(new Taking(taker, at, gone || track.Out));
            }
            if (!back)
                continue;
            along = null;
            if (!gone && there.Row.Taken == 0 && there.Column.Taken == 0)
                there.Returned();
        }
        var now = along ?? there;
        return new Standing(now.Sheet, new CellRef(Place(now.Row, true), Place(now.Column, false)), now.Takers);

        bool Follow(Track track, LineEdit edit, Step step, out bool returned)
        {
            var (strip, at) = (edit.Rows ? track.Row : track.Column, track.Cell);
            var was = strip.Taken;
            returned = false;
            if (!Along(strip, step))
                return false;
            if (was == 0 && strip.Taken != 0 && numbers.TryGetValue(step.By, out var taker))
                track.Takers.Add(new Taking(taker, at, gone || track.Out));
            else if (was != 0 && strip.Taken == 0)
            {
                track.Return(was);
                returned = true;
            }
            return true;
        }

        int Place(Spot strip, bool rows) => strip.Taken != 0 && numbers.TryGetValue(strip.Taken, out var taker) && taker.Spots.Count > 0
            ? (rows ? taker.Spots[0].Area.Row : taker.Spots[0].Area.Column) + strip.Within : rows ? strip.Area.Row : strip.Area.Column;
    }

    /// <summary>A cell of a change that is taken back, which did not go back with it: a later change had its row or its column out.</summary>
    sealed record Late(Entry From, CellRef Cell, LoggedCell? Held, System.Xml.Linq.XElement? Look);

    /// <summary>These cells by the number of the change they wait for.</summary>
    readonly Dictionary<int, List<Late>> late = [];

    /// <summary>The changes that were taken back while later ones had rows or columns out that cross them.</summary>
    readonly List<Entry> crossed = [];

    /// <summary>How many contents of cells wait for a row or a column to come back.</summary>
    public int Awaiting => late.Values.Sum(l => l.Count(c => c.Held != null));

    void Wait(int taker, Late cell)
    {
        if (!late.TryGetValue(taker, out var list))
            late[taker] = list = [];
        list.Add(cell);
    }

    /// <summary>Finds the cells that wait on from earlier rejections, which Excel has forgotten by then (measured).</summary>
    public void Await()
    {
        late.Clear();
        foreach (var entry in crossed)
        {
            foreach (var cell in Cells(entry))
            {
                if (Taker(entry, cell.Cell) is var taker && taker != 0)
                    Wait(taker, cell);
            }
        }
    }

    /// <summary>The change a cell waits for that a change took away which was taken back; 0 where it is back, or will not be.</summary>
    int Taker(Entry entry, CellRef cell)
    {
        var (row, column, back) = (Strip(entry, true, cell.Row), Strip(entry, false, cell.Column), false);
        var after = After(entry);
        if (!Spend(after.Length * 40L))
            return 0;
        foreach (var step in after)
        {
            if (step.Edit is LineEdit edit && ReferenceEquals(edit.Sheet, entry.Sheet) && !Along(edit.Rows ? row : column, step))
                return 0;
            back |= step.Undone == entry.Record.Id;
            if (back && row.Taken == 0 && column.Taken == 0)
                return 0;
        }
        return !back ? 0 : row.Taken != 0 ? row.Taken : column.Taken;
    }

    /// <summary>The cells a change took away as its record has them, where they were then.</summary>
    IEnumerable<Late> Cells(Entry entry)
    {
        var element = entry.Record.Element;
        var main = element.Name.Namespace;
        if (entry.Sheet == null || entry.Spots.Count == 0)
            yield break;
        // The formats of cells that held nothing.
        var count = 0;
        var within = RangeRef.TryParse((string?)element.Attribute(entry.Kind == TrackedChangeKind.CellsMoved ? "destination" : "ref"), out var place) ? place : default;
        foreach (var record in element.Elements(main + "rfmt"))
        {
            if (ChangeLog.Flag(record, "xfDxf") || record.Element(main + "dxf") is not { HasElements: true } look || !RangeRef.TryParseList((string?)record.Attribute("sqref") ?? "", out var areas))
                continue;
            foreach (var area in areas.Select(a => a.Intersect(within)).OfType<RangeRef>())
            {
                for (var i = 0; i < area.Count && count++ < Grid.Rows && Spend(2_000); i++)
                    yield return new Late(entry, new CellRef(area.Row + (int)(i / area.Columns), area.Column + (int)(i % area.Columns)), null, look);
            }
        }
        foreach (var record in element.Elements(main + "rcc"))
        {
            if (LoggedCell.Read(record.Element(main + "nc"), book) is not { } held)
                continue;
            var look = record.Element(main + "ndxf");
            if (!held.IsEmpty || look != null)
                yield return new Late(entry, held.Cell, held.IsEmpty ? null : held, look);
        }
    }

    /// <summary>Has a formula a change took away follow the edits since, that change among them or not, and with the others those to come.</summary>
    Written Since(Written formula, Entry entry, bool own)
    {
        var list = still ? every : steps;
        for (var i = Math.Max((still ? entry.Behind : entry.Since) - (own ? 1 : 0), 0); i < list.Count && Spend(500); i++)
        {
            var (edit, by, undone) = list[i];
            var debts = new List<Debt>();
            Through(formula, edit, new ReferenceRewriter(book, edit), undone == 0 ? debts : null);
            if (debts.Count == 0 || numbers.GetValueOrDefault(by) is not { } taker)
                continue;
            if (Settled.Contains(by))
                owed.AddRange(debts.Select(d => (taker, d)));
            else
                taker.Debts.AddRange(debts);
        }
        formulas.Add(formula);
        return formula;
    }

    /// <summary>Notes that cells are back: the workbook holds their formulas again.</summary>
    public void Returned(List<Kept> kept)
    {
        foreach (var cell in kept)
        {
            if (cell.Formula is not { } formula)
                continue;
            formula.At = CellAt(formula.At!.Sheet, cell.Cell);
            Show(new Holder(formula.At, null, ""), formula);
        }
    }

    /// <summary>
    /// The cells a reference names, or a change, once a change that took some of them is taken back; null where they are gone otherwise.
    /// </summary>
    /// <param name="area">The cells it named before that change.</param>
    /// <param name="now">What it names now that the change is taken back; null where it lost all its cells.</param>
    /// <param name="waits">Whether it has to wait for rows or columns that another change has out.</param>
    public RangeRef? Wanted(Entry entry, RangeRef area, RangeRef? now, out bool waits)
    {
        waits = false;
        if (now is not { } rest || Rows(entry) is not { } rows)
        {
            var (first, last) = (Place(entry, area.First, entry, out var one), Place(entry, area.Last, entry, out var other));
            waits = one != 0 || other != 0;
            return first is { } a && last is { } b && a.Row <= b.Row && a.Column <= b.Column ? new RangeRef(a.Row, a.Column, b.Row, b.Column) : null;
        }
        // Of one that lost an edge to lines taken out the other edge is where it is now, and so are those across them.
        var (line, own) = (entry.Lines, entry.Spots[0].Area);
        int? from = Edge(entry, rows, rows ? area.Row : area.Column, entry, out _), to = Edge(entry, rows, rows ? area.LastRow : area.LastColumn, entry, out _);
        var (start, end) = rows ? (rest.Row, rest.LastRow) : (rest.Column, rest.LastColumn);
        var before = rows ? area.Row < line.Row : area.Column < line.Column;
        var behind = rows ? area.LastRow > line.LastRow : area.LastColumn > line.LastColumn;
        // It has the line already where others that came back lie around it.
        if (before || start < from)
            from = start;
        if (behind || end > to)
            to = end;
        // Lines that were inside, of which one side is out as well by now, come back at its edge.
        if (before && behind)
        {
            if ((rows ? own.LastRow : own.LastColumn) == start - 1)
                from = rows ? own.Row : own.Column;
            if ((rows ? own.Row : own.Column) == end + 1)
                to = rows ? own.LastRow : own.LastColumn;
        }
        return from is { } begin && to is { } stop && begin <= stop ? rows ? rest with { Row = begin, LastRow = stop } : rest with { Column = begin, LastColumn = stop } : null;
    }

    /// <summary>The edits that came after a change.</summary>
    ReadOnlySpan<Step> After(Entry entry) => CollectionsMarshal.AsSpan(steps)[Math.Min(entry.Since, steps.Count)..];

    /// <summary>
    /// Where a cell goes that a change took away once a change is taken back, that one or another that had its row or its column out since; null where it does not.
    /// </summary>
    /// <param name="taker">The change that has them out besides; 0 where they went with lines that were put in, which are gone for good.</param>
    CellRef? Place(Entry entry, CellRef cell, Entry back, out int taker)
    {
        taker = 0;
        return Edge(entry, true, cell.Row, back, out taker) is { } row && Edge(entry, false, cell.Column, back, out taker) is { } column ? new CellRef(row, column) : null;
    }

    /// <summary>The same for a row or a column of it.</summary>
    int? Edge(Entry entry, bool rows, int line, Entry back, out int taker)
    {
        taker = 0;
        // The line it took out itself is where the change's own place is.
        var own = entry.Kind == (rows ? TrackedChangeKind.RowsDeleted : TrackedChangeKind.ColumnsDeleted);
        if ((own ? entry.Spots[0] : Line(entry, rows, line)) is not { } strip)
            return null;
        var within = own ? Math.Clamp(line - (rows ? entry.Lines.Row : entry.Lines.Column), 0, (rows ? strip.Area.Rows : strip.Area.Columns) - 1) : 0;
        if (strip.Taken == 0 || own && back == entry)
            return (rows ? strip.Area.Row : strip.Area.Column) + within;
        if (strip.Taken == back.Record.Id)
            return (rows ? back.Spots[0].Area.Row : back.Spots[0].Area.Column) + strip.Within + within;
        taker = strip.Taken;
        return null;
    }

    /// <summary>A row or a column that was there when a change was made, where it is now; null where it went with lines that were put in.</summary>
    Spot? Line(Entry entry, bool rows, int line)
    {
        var after = After(entry);
        if (!Spend(after.Length * 20L))
            return null;
        var strip = Strip(entry, rows, line);
        foreach (var step in after)
        {
            if (step.Edit is LineEdit edit && edit.Rows == rows && ReferenceEquals(edit.Sheet, entry.Sheet) && !Along(strip, step))
                return null;
        }
        return strip;
    }

    static Spot Strip(Worksheet sheet, bool rows, int line) => new(0, 0, sheet, rows ? new RangeRef(line, 0, line, Grid.Columns - 1) : new RangeRef(0, line, Grid.Rows - 1, line));

    /// <summary>A row or a column as it was when a change was made, which may have taken it out.</summary>
    static Spot Strip(Entry entry, bool rows, int line)
    {
        var strip = Strip(entry.Sheet!, rows, line);
        if (entry.Kind == (rows ? TrackedChangeKind.RowsDeleted : TrackedChangeKind.ColumnsDeleted))
            (strip.Taken, strip.ByRows, strip.Within) = (entry.Record.Id, rows, rows ? Math.Clamp(line - entry.Lines.Row, 0, entry.Lines.Rows - 1) : Math.Clamp(line - entry.Lines.Column, 0, entry.Lines.Columns - 1));
        return strip;
    }

    /// <summary>Has a row or a column follow lines that were put in or taken out; false where it was one of those a rejection took out.</summary>
    static bool Along(Spot strip, Step step)
    {
        var there = strip.Taken == 0;
        Carried(strip, step.Edit, step.By, step.Undone);
        if (there && strip.Under != null)
            return false;
        // Where it only waits others may go.
        strip.Under = null;
        return true;
    }

    /// <summary>Whether a change puts in or takes out rows, or columns; null for another one.</summary>
    static bool? Rows(Entry entry) => entry.Kind switch
    {
        TrackedChangeKind.RowsInserted or TrackedChangeKind.RowsDeleted => true,
        TrackedChangeKind.ColumnsInserted or TrackedChangeKind.ColumnsDeleted => false,
        _ => null,
    };

    /// <summary>Puts a place whose lines come back where these are now: other lines may have come back before them since.</summary>
    static void Return(Spot spot, CellEdit edit, int within)
    {
        var (held, count) = (spot.Area, edit is LineEdit { Rows: true } ? spot.Area.Rows : spot.Area.Columns);
        if (edit is not LineEdit { Insert: true } back || within + count > back.Count)
            return;
        var first = back.At + within;
        spot.Area = back.Rows ? new RangeRef(first, held.Column, first + count - 1, held.LastColumn) : new RangeRef(held.Row, first, held.LastRow, first + count - 1);
    }

    /// <summary>Carries a place through an edit; false where it is on another sheet now.</summary>
    static bool Carried(Spot spot, CellEdit edit, int by, int undone)
    {
        if (undone != 0 && spot.Covered && spot.Under!.Contains(undone))
            spot.Covered = false;
        if (undone != 0 && (spot.Owner == undone || spot.Undone == undone || spot.Taken == undone))
        {
            if (spot.Taken != undone)
                return true;
            if (spot.Owner != undone)
                Return(spot, edit, spot.Within);
            (spot.Taken, spot.Within, spot.ByRows, spot.Crossed) = (spot.Crossed, spot.Across, spot.CrossedByRows, 0);
            return true;
        }
        if (undone != 0 && spot.Crossed == undone)
        {
            Return(spot, edit, spot.Across);
            spot.Crossed = 0;
            return true;
        }
        // Lines a rejection takes out leave a place that lies in them as it is; and where they had been put in before the change was made,
        // its place is as large as it was then (measured: B20:C21 are listed as A15:B16 once an earlier change is rejected that had put in
        // column B, not as A15:A16). Lines that came between its cells later leave it as it was before them.
        if (undone != 0 && edit is LineEdit { Insert: false } lines && ReferenceEquals(lines.Sheet, spot.Sheet)
            && (Area(lines).Contains(spot.Area) || spot.Owner > undone && Area(lines).Intersects(spot.Area)))
        {
            // Whole rows are in no columns.
            if (lines.Rows ? spot.Area.Rows < Grid.Rows : spot.Area.Columns < Grid.Columns)
                (spot.Under ??= []).Add(by);
            return true;
        }
        if ((spot.Taken != 0 || spot.Still) && edit is BlockMove)
            return true;
        var (to, area) = (spot.Sheet, spot.Area);
        switch (edit.Map(ref to, ref area, spot.Area.IsSingleCell))
        {
            case Fate.Lost:
                var taker = edit as LineEdit;
                var within = taker == null ? 0 : (taker.Rows ? spot.Area.Row : spot.Area.Column) - taker.At;
                if (undone == 0 && spot.Taken == 0)
                    (spot.Taken, spot.Within, spot.ByRows) = (by, within, taker?.Rows);
                else if (undone == 0 && spot.Taken == spot.Owner && !spot.Covered && taker != null)
                {
                    (spot.Under ??= []).Add(by);
                    spot.Covered = true;
                }
                else if (undone == 0 && spot.Gone && spot.Crossed == 0 && taker != null && taker.Rows != spot.ByRows)
                    (spot.Crossed, spot.Across, spot.CrossedByRows) = (by, within, taker.Rows);
                return true;
            case Fate.Moved:
                spot.Area = area;
                if (ReferenceEquals(to, spot.Sheet))
                    return true;
                spot.Sheet = to;
                return false;
            default:
                return true;
        }
    }

    /// <summary>Gives a formula written under the names the sheets had once the names they have now.</summary>
    /// <param name="saved">The names the sheets had when the log was saved the formula stands in, which are looked up first.</param>
    sealed class SheetsNow(IReadOnlyDictionary<string, Worksheet> named, IReadOnlyDictionary<string, Worksheet>? saved) : NodeRewriter
    {
        public ParsedFormula Of(ParsedFormula formula)
        {
            var root = Visit(formula.Root);
            return ReferenceEquals(root, formula.Root) ? formula : new ParsedFormula(root, formula.Trailing);
        }

        SheetPrefix? Now(SheetPrefix? prefix)
        {
            if (prefix is not { Book: null, First: { } first, Last: null } || (saved?.GetValueOrDefault(first) ?? named.GetValueOrDefault(first)) is not { } sheet || string.Equals(sheet.Name, first, StringComparison.Ordinal))
                return prefix;
            return ReferenceRewriter.Prefix(sheet);
        }

        protected override Node Reference(RefNode node)
        {
            var prefix = Now(node.Sheet);
            return ReferenceEquals(prefix, node.Sheet) ? node : new RefNode
            {
                Space = node.Space, Sheet = prefix, Kind = node.Kind, Row1 = node.Row1, Row2 = node.Row2, Column1 = node.Column1, Column2 = node.Column2,
                RowAbsolute1 = node.RowAbsolute1, RowAbsolute2 = node.RowAbsolute2, ColumnAbsolute1 = node.ColumnAbsolute1, ColumnAbsolute2 = node.ColumnAbsolute2,
            };
        }

        protected override Node Named(NameNode node)
        {
            var prefix = Now(node.Sheet);
            return ReferenceEquals(prefix, node.Sheet) ? node : new NameNode(prefix, node.Name) { Space = node.Space };
        }
    }
}
