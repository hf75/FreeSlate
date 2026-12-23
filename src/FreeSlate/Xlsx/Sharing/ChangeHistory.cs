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
    }

    /// <summary>A formula a change names, with the cell its references count from.</summary>
    public sealed class Written(ParsedFormula parts, Spot? at)
    {
        public ParsedFormula Parts = parts;

        /// <summary>The cell; null for a defined name's formula.</summary>
        public readonly Spot? At = at;
        public int Row => At?.Area.Row ?? 0;
        public int Column => At?.Area.Column ?? 0;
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

        /// <summary>The references the change took cells from, in the order of the log.</summary>
        public List<Loss> Lost = [];

        /// <summary>The earlier changes in whose lines or cells it was made: it has to go before they can.</summary>
        public HashSet<Entry>? On;

        /// <summary>The places that lost a part of theirs to the lines it took out, with what they were before it.</summary>
        public List<(Spot Spot, RangeRef Before)>? Cut;

        /// <summary>The changes this one won against or takes back: it is the one that stands.</summary>
        public List<int> Losing = [];
        public bool Reviewed;

        /// <summary>Its place among the changes, how many edits had moved cells when it was made, and the names the sheets had then.</summary>
        public int Index, Since;
        public IReadOnlyDictionary<string, Worksheet> SheetNames = Nobody;
        static readonly Dictionary<string, Worksheet> Nobody = [];

        /// <summary>Whether Excel lists the change.</summary>
        public bool Listed => Kind < TrackedChangeKind.Format && Record.Id > 0;
    }

    readonly Workbook book;

    /// <summary>The log the changes are read from.</summary>
    public readonly ChangeLog Log;

    /// <summary>The changes in the order they were made.</summary>
    public readonly List<Entry> Entries = [];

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

    /// <summary>The changes that took lines out, by their numbers.</summary>
    readonly Dictionary<int, Entry> deletions = [];

    /// <summary>The names the sheets had when the change that is read was made: a new list for each that was renamed.</summary>
    Dictionary<string, Worksheet> named = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>An edit that moved cells, with the numbers of its change and of the one it takes back.</summary>
    sealed record Step(CellEdit Edit, int By, int Undone);

    /// <summary>The edits that moved cells, in their order; one that was taken back right after it is none.</summary>
    readonly List<Step> steps = [];

    /// <param name="since">What was changed since the last change of the log that moved cells or sheets.</param>
    public ChangeHistory(Workbook book, ChangeLog log, Dictionary<int, Worksheet> sheets, IReadOnlyList<SharedEdit> since)
    {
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

        for (var i = 0; i < records.Count; i++)
        {
            // What a change takes back is named by the record behind it.
            var undone = records[i].Undoes && i + 1 < records.Count && records[i + 1] is { Name: "rcft" } next && next.Save == records[i].Save ? next.Id : 0;
            if (Add(records[i], undone) is { } entry)
                entry.Reviewed = reviewed.Contains(records[i].Id);
        }
        var number = 0;
        foreach (var edit in since.OfType<CellsEdited>())
            Carry(edit.Edit, --number, 0);
    }

    /// <summary>A sheet's name in a log, which stands behind the file's: "[Book1.xlsx]Data".</summary>
    static string SheetName(string? text) => text == null ? "" : text.StartsWith('[') && text.LastIndexOf(']') is > 0 and var at ? XName(text[(at + 1)..]) : XName(text);

    static string XName(string text) => Strings.XString.Decode(text);

    /// <summary>Takes in a change that came after all others: what it moves carries the places and formulas of the others along. Null for a record that is no change.</summary>
    /// <param name="undone">The number of the change it takes back, 0 for one that was made by itself.</param>
    public Entry? Add(ChangeLog.Record record, int undone)
    {
        var entry = Read(record, undone);
        if (entry == null)
            return null;
        (entry.Index, entry.Since, entry.SheetNames) = (Entries.Count, steps.Count, named);
        Entries.Add(entry);
        return entry;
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
                var edit = Lines(sheet, rows, insert, lines);
                if (!insert)
                    Ground(entry, sheet, lines);
                entry.Cut = Carry(edit, record.Id, undone);
                if (insert)
                    Ground(entry, sheet, lines);
                else
                    Losses(entry, undone, edit, sheet);
                entry.Spots.Add(Place(record, undone, sheet, lines));
                // Lines that were taken out have the place they had: it follows later changes as though they were there.
                if (!insert)
                {
                    entry.Spots[0].Taken = record.Id;
                    deletions.TryAdd(record.Id, entry);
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
                Carry(move, record.Id, undone);
                Losses(entry, undone, move, sheet);
                entry.Spots.Add(Place(record, undone, sheet, move.Destination));
                entry.From = Place(record, undone, from, source);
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
                {
                    named = new Dictionary<string, Worksheet>(named, StringComparer.OrdinalIgnoreCase);
                    named.Remove(entry.OldName);
                    named[entry.Name] = sheet;
                }
                return entry;
            }
            // What a view of the workbook keeps in names of its own is no change of anybody's.
            case "rdn" when !ChangeLog.Flag(element, "customView"):
            {
                var entry = new Entry(record, TrackedChangeKind.Name) { Name = XName((string?)element.Attribute("name") ?? ""), Owner = Sheets.GetValueOrDefault(ChangeLog.Number(element, "localSheetId")) };
                (entry.Old, entry.New) = (Formula(element.Element(main + "oldFormula")?.Value, null), Formula(element.Element(main + "formula")?.Value, null));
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
                return null;
            default:
                return null;
        }
    }

    /// <summary>Has the formulas of the history name a sheet as it is called now, once it was renamed in the workbook.</summary>
    public void Renamed(string before, Worksheet sheet)
    {
        var names = new SheetsNow(new Dictionary<string, Worksheet>(StringComparer.OrdinalIgnoreCase) { [before] = sheet });
        foreach (var written in formulas)
            written.Parts = names.Of(written.Parts);
    }

    /// <summary>The references a log says an edit took cells from; those it did not take any from are left out.</summary>
    /// <param name="of">The sheet of the cells that were taken.</param>
    void Losses(Entry entry, int undone, CellEdit edit, Worksheet of)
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
                at = Follow(0, 0, sheet, new RangeRef(row, column, row, column));
            }
            var (left, area) = (of, lost.Area);
            if (!whole)
                _ = edit.Map(ref left, ref area, false);
            entry.Lost.Add(new Loss(lost, at, whole ? null : Follow(0, 0, left, area)));
        }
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
            }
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
            if (spot.Gone || !ReferenceEquals(spot.Sheet, sheet) || !spot.Area.Intersects(area) || entry.On?.Contains(ground) == true)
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
                (entry.On ??= []).Add(ground);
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
        return Formula(cell.Formula, entry.Spots.FirstOrDefault()) with { Fills = cell.Fills };
    }

    Content Formula(string? text, Spot? at)
    {
        if (text == null)
            return Content.Nothing;
        Written? written = null;
        if (FormulaParser.TryParse(text, at?.Area.Row ?? 0, at?.Area.Column ?? 0) is { } parts)
        {
            written = new Written(new SheetsNow(named).Of(parts), at);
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
    /// <returns>The places it took a part of, with what they were.</returns>
    List<(Spot Spot, RangeRef Before)>? Carry(CellEdit edit, int by, int undone)
    {
        Settle(edit, by, undone);
        cells = null;
        work += formulas.Count * 200L;
        foreach (var sheet in edit.Sheets)
            work += (spots.GetValueOrDefault(sheet)?.Count ?? 0) * 20L;
        if (!Followed)
            return null;
        var rewriter = new ReferenceRewriter(book, edit);
        foreach (var written in formulas)
        {
            if (written.At is not { } at)
                written.Parts = rewriter.Name(written.Parts) ?? written.Parts;
            else if (!at.Gone)
            {
                var (sheet, row, column) = (at.Sheet, at.Area.Row, at.Area.Column);
                // The formula of a cell that is taken out reads on as it did.
                if (!edit.Place(ref sheet, ref row, ref column))
                    (sheet, row, column) = (at.Sheet, at.Area.Row, at.Area.Column);
                written.Parts = rewriter.Cell(written.Parts, at.Sheet, at.Area.Row, at.Area.Column, sheet, row, column) ?? written.Parts;
            }
        }
        List<Spot>? moved = null;
        List<(Spot, RangeRef)>? cut = null;
        foreach (var sheet in edit.Sheets)
        {
            if (!spots.TryGetValue(sheet, out var list))
                continue;
            var kept = 0;
            for (var i = 0; i < list.Count; i++)
            {
                var (spot, before) = (list[i], list[i].Area);
                if (Carried(spot, edit, by, undone))
                    list[kept++] = spot;
                else
                    (moved ??= []).Add(spot);
                if (edit is LineEdit { Insert: false } && (spot.Area.Rows < before.Rows || spot.Area.Columns < before.Columns))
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
        // Lines that come back are a part again of what they were a part of.
        if (undone != 0 && edit is LineEdit { Insert: true } && deletions.GetValueOrDefault(undone) is { Cut: { } cuts } deletion)
        {
            foreach (var (spot, before) in cuts)
            {
                if (!spot.Gone && Wanted(deletion, before, spot.Area) is { } whole)
                    spot.Area = whole;
            }
        }
        return cut;
    }

    /// <summary>Whether every place could be followed: a history too long for it shows places as they were, and none of its changes can be rejected.</summary>
    public bool Followed => work <= Most;

    /// <summary>Keeps an edit for what is asked of it later. One that takes back the last of them leaves nothing: what was read before that one reads on as if there had been neither.</summary>
    void Settle(CellEdit edit, int by, int undone)
    {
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
    /// <param name="Held">What it held, its formula as it reads now; null where it had a format alone.</param>
    /// <param name="Look">What its format had that others have not.</param>
    public sealed record Kept(CellRef Cell, LoggedCell? Held, System.Xml.Linq.XElement? Look);

    /// <summary>The cells a change took away, those of a line that was taken out or those that others were moved onto, with where they go when it is taken back.</summary>
    public List<Kept> Away(Entry entry)
    {
        var kept = new List<Kept>();
        var element = entry.Record.Element;
        var main = element.Name.Namespace;
        if (entry.Sheet is not { } sheet || entry.Spots.Count == 0)
            return kept;
        var names = new SheetsNow(entry.SheetNames);
        // The formats of cells that held nothing.
        var within = RangeRef.TryParse((string?)element.Attribute(entry.Kind == TrackedChangeKind.CellsMoved ? "destination" : "ref"), out var place) ? place : default;
        foreach (var record in element.Elements(main + "rfmt"))
        {
            if (ChangeLog.Flag(record, "xfDxf") || record.Element(main + "dxf") is not { HasElements: true } look || !RangeRef.TryParseList((string?)record.Attribute("sqref") ?? "", out var areas))
                continue;
            foreach (var area in areas.Select(a => a.Intersect(within)).OfType<RangeRef>())
            {
                for (var i = 0; i < area.Count && kept.Count < Grid.Rows && Spend(2_000); i++)
                {
                    if (Place(entry, new CellRef(area.Row + (int)(i / area.Columns), area.Column + (int)(i % area.Columns))) is { } at)
                        kept.Add(new Kept(at, null, look));
                }
            }
        }
        foreach (var record in element.Elements(main + "rcc"))
        {
            if (LoggedCell.Read(record.Element(main + "nc"), book) is not { } held)
                continue;
            var look = record.Element(main + "ndxf");
            if (Place(entry, held.Cell) is not { } cell || held.IsEmpty && look == null)
                continue;
            if (held.Formula != null && FormulaParser.TryParse(held.Formula, held.Cell.Row, held.Cell.Column) is { } parts)
                held = held with { Formula = FormulaWriter.Write(Now(names.Of(parts), entry, held.Cell), held.Cell.Row, held.Cell.Column) };
            kept.Add(new Kept(cell, held.IsEmpty ? null : held, look));
        }
        return kept;
    }

    /// <summary>
    /// The cells a reference names, or a change, once a change that took some of them is taken back; null where they are gone otherwise.
    /// </summary>
    /// <param name="area">The cells it named before that change.</param>
    /// <param name="now">What it names now that the change is taken back; null where it lost all its cells.</param>
    public RangeRef? Wanted(Entry entry, RangeRef area, RangeRef? now)
    {
        var (first, last) = (Place(entry, area.First), Place(entry, area.Last));
        // Of a reference that lost an edge to lines taken out the other edge is where it is now.
        if (now is { } rest && entry.Kind is TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted && RangeRef.TryParse((string?)entry.Record.Element.Attribute("ref"), out var line))
        {
            var rows = entry.Kind == TrackedChangeKind.RowsDeleted;
            if (rows ? area.Row < line.Row : area.Column < line.Column)
                first = rest.First;
            if (rows ? area.LastRow > line.LastRow : area.LastColumn > line.LastColumn)
                last = rest.Last;
        }
        return first is { } a && last is { } b && a.Row <= b.Row && a.Column <= b.Column ? new RangeRef(a.Row, a.Column, b.Row, b.Column) : null;
    }

    /// <summary>The edits that came after a change.</summary>
    ReadOnlySpan<Step> After(Entry entry) => CollectionsMarshal.AsSpan(steps)[Math.Min(entry.Since, steps.Count)..];

    /// <summary>Where a cell that a change took away goes: its line follows the change's own place, the rest later edits; null where its row or column is gone itself.</summary>
    CellRef? Place(Entry entry, CellRef cell)
    {
        var after = After(entry);
        if (!Spend(after.Length * 20L))
            return null;
        var (sheet, own) = (entry.Sheet!, entry.Spots[0]);
        var (row, column) = (cell.Row, cell.Column);
        var lines = entry.Kind switch { TrackedChangeKind.RowsDeleted => true, TrackedChangeKind.ColumnsDeleted => false, _ => (bool?)null };
        if (after.Length > 0 && lines != true)
        {
            var strip = new Spot(entry.Record.Id, 0, sheet, new RangeRef(row, 0, row, Grid.Columns - 1));
            foreach (var step in after)
            {
                if (step.Edit is LineEdit { Rows: true } edit && ReferenceEquals(edit.Sheet, sheet))
                    Carried(strip, edit, step.By, step.Undone);
            }
            if (strip.Taken != 0)
                return null;
            row = strip.Area.Row;
        }
        if (after.Length > 0 && lines != false)
        {
            var strip = new Spot(entry.Record.Id, 0, sheet, new RangeRef(0, column, Grid.Rows - 1, column));
            foreach (var step in after)
            {
                if (step.Edit is LineEdit { Rows: false } edit && ReferenceEquals(edit.Sheet, sheet))
                    Carried(strip, edit, step.By, step.Undone);
            }
            if (strip.Taken != 0)
                return null;
            column = strip.Area.Column;
        }
        return new CellRef(lines == true ? own.Area.Row : row, lines == false ? own.Area.Column : column);
    }

    /// <summary>
    /// A formula of a cell that was taken away, as it reads after later edits. It counts its rows with the line that was taken
    /// out, later edits count them without it.
    /// </summary>
    ParsedFormula Now(ParsedFormula parts, Entry entry, CellRef cell)
    {
        var after = After(entry);
        if (!Spend(after.Length * 300L))
            return parts;
        if (after.Length == 0 || !RangeRef.TryParse((string?)entry.Record.Element.Attribute("ref"), out var line))
            line = default;
        var gone = entry.Kind is TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted;
        var sheet = entry.Sheet!;
        var own = new Spot(entry.Record.Id, 0, sheet, line) { Taken = entry.Record.Id };
        foreach (var step in after)
        {
            foreach (var edit in gone ? Beside(step.Edit, sheet, own.Area, entry.Kind == TrackedChangeKind.RowsDeleted) : [step.Edit])
                parts = new ReferenceRewriter(book, edit).Cell(parts, sheet, cell.Row, cell.Column, sheet, cell.Row, cell.Column) ?? parts;
            if (gone && step.Edit.Touches(sheet))
                Carried(own, step.Edit, step.By, step.Undone);
        }
        return parts;
    }

    /// <summary>An edit as it is when a line that was taken out before it is counted still: what lies behind the line is one further.</summary>
    static IEnumerable<CellEdit> Beside(CellEdit edit, Worksheet sheet, RangeRef line, bool rows)
    {
        var (at, count) = rows ? (line.Row, line.Rows) : (line.Column, line.Columns);
        switch (edit)
        {
            case LineEdit lines when ReferenceEquals(lines.Sheet, sheet) && lines.Rows == rows:
                if (lines.Insert || lines.Last < at || lines.At >= at)
                {
                    // Lines put in where the line was go before it.
                    var further = lines.Insert ? lines.At > at : lines.At >= at;
                    yield return further ? new LineEdit(sheet, rows, lines.Insert, lines.At + count, lines.Count, lines.BandFirst, lines.BandLast) : lines;
                    yield break;
                }
                yield return new LineEdit(sheet, rows, false, at + count, lines.Last - at + 1, lines.BandFirst, lines.BandLast);
                yield return new LineEdit(sheet, rows, false, lines.At, at - lines.At, lines.BandFirst, lines.BandLast);
                yield break;
            case BlockMove move:
                RangeRef Further(Worksheet of, RangeRef block)
                {
                    if (!ReferenceEquals(of, sheet) || (rows ? block.LastRow < at : block.LastColumn < at))
                        return block;
                    var (r, c) = rows ? (count, 0) : (0, count);
                    return (rows ? block.Row >= at : block.Column >= at) ? new RangeRef(block.Row + r, block.Column + c, block.LastRow + r, block.LastColumn + c)
                        : new RangeRef(block.Row, block.Column, block.LastRow + r, block.LastColumn + c);
                }
                var (source, target) = (Further(move.Sheet, move.Block), Further(move.Target, move.Destination));
                if (source.LastRow < Grid.Rows && source.LastColumn < Grid.Columns && target.Row + source.Rows <= Grid.Rows && target.Column + source.Columns <= Grid.Columns)
                    yield return new BlockMove(move.Sheet, source, move.Target, target.First);
                yield break;
            default:
                yield return edit;
                yield break;
        }
    }

    /// <summary>Carries a place through an edit; false where it is on another sheet now.</summary>
    static bool Carried(Spot spot, CellEdit edit, int by, int undone)
    {
        if (undone != 0 && (spot.Owner == undone || spot.Undone == undone || spot.Taken == undone))
        {
            if (spot.Taken == undone)
                spot.Taken = 0;
            return true;
        }
        // Lines a rejection takes out leave a place that lies in them as it is, and a change's place they are a part of as large as it was
        // (measured: cells B20:C21 that were moved are listed as A15:B16 after column B was put in and that was rejected, not as A15:A16).
        if (undone != 0 && edit is LineEdit { Insert: false } lines && ReferenceEquals(lines.Sheet, spot.Sheet)
            && (Area(lines).Contains(spot.Area) || spot.Owner != 0 && Area(lines).Intersects(spot.Area)))
            return true;
        if (spot.Taken != 0 && edit is BlockMove)
            return true;
        var (to, area) = (spot.Sheet, spot.Area);
        switch (edit.Map(ref to, ref area, spot.Area.IsSingleCell))
        {
            case Fate.Lost:
                if (undone == 0 && spot.Taken == 0)
                    spot.Taken = by;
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
    sealed class SheetsNow(IReadOnlyDictionary<string, Worksheet> named) : NodeRewriter
    {
        public ParsedFormula Of(ParsedFormula formula)
        {
            var root = Visit(formula.Root);
            return ReferenceEquals(root, formula.Root) ? formula : new ParsedFormula(root, formula.Trailing);
        }

        SheetPrefix? Now(SheetPrefix? prefix)
        {
            if (prefix is not { Book: null, First: { } first, Last: null } || !named.TryGetValue(first, out var sheet) || string.Equals(sheet.Name, first, StringComparison.Ordinal))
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
