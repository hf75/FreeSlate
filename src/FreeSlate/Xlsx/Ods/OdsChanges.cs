using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sharing;

namespace FreeSlate.Xlsx.Ods;

/// <summary>What a user changed at a time, as the records of a shared workbook's history; and which changes were accepted.</summary>
sealed record OdsSave(string User, DateTime Time, List<XElement> Records);

/// <summary>What a cell of the history held.</summary>
/// <param name="Before">Its formula as it read then, where the file says that because cells it named are out by now.</param>
sealed record OdsHeld(LoggedCell Cell, string? Before = null)
{
    public LoggedCell Then => Before == null ? Cell : Cell with { Formula = Before };
}

/// <summary>
/// Reads the changes a spreadsheet keeps (table:tracked-changes) as the history of a shared workbook. The file says of
/// each where its cells are now, and its formulas as they read now (measured with LibreOffice); a history says all as it was
/// when the change was made. So the changes are gone through from the last to the first, and each that moved cells is taken
/// back for all that came before it.
/// </summary>
sealed class OdsChanges
{
    /// <summary>The most changes that are read, and the most steps of taking them back: a file beyond them keeps its changes, but they are not listed.</summary>
    const int Most = 200_000;
    const long MostSteps = 300_000_000;

    /// <summary>A cell that was lost with rows, columns or cells written over, with what it held.</summary>
    sealed class Gone(Place place, OdsHeld? held)
    {
        public readonly Place Place = place;
        public OdsHeld? Held = held;
    }

    /// <summary>Cells of a sheet, or whole rows or columns of it.</summary>
    sealed class Place(int sheet, RangeRef area)
    {
        public readonly int Sheet = sheet;
        public RangeRef Area = area;

        /// <summary>Of a cell that was lost: the later changes that took the place it stood at.</summary>
        public List<Change>? Also;
    }

    sealed class Change(XElement element, string kind, Place at)
    {
        /// <summary>Its number in the history: its place among all the file says, those that cannot be read among them.</summary>
        public int Number;
        public readonly string Id = (string?)element.Attribute(OdsNs.XTable + "id") ?? "";
        public readonly string Undoes = (string?)element.Attribute(OdsNs.XTable + "rejecting-change-id") ?? "";
        public readonly string State = (string?)element.Attribute(OdsNs.XTable + "acceptance-state") ?? "pending";
        public readonly string User = (string?)element.Element(OdsNs.XOffice + "change-info")?.Element(OdsNs.XDc + "creator") ?? "";
        public readonly DateTime Time = DateTime.TryParse((string?)element.Element(OdsNs.XOffice + "change-info")?.Element(OdsNs.XDc + "date"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time)
            ? new DateTime(time.Year, time.Month, time.Day, time.Hour, time.Minute, time.Second, DateTimeKind.Unspecified) : new DateTime(1970, 1, 1);

        /// <summary>What it is: "cell", "insert", "delete", "move" or "sheet".</summary>
        public readonly string Kind = kind;

        /// <summary>The cells, the lines or, for a move, where they went; and where they came from.</summary>
        public readonly Place At = at;
        public Place? From;

        /// <summary>Whether rows are put in or taken out; columns otherwise.</summary>
        public bool Rows;
        public OdsHeld? Old, New;

        /// <summary>The change of the cell before this one.</summary>
        public Change? Before;

        /// <summary>The references formulas lost to it, where the file says them.</summary>
        public readonly List<XElement> Undo = element.Elements(Docx.Wml.Own + "undo").ToList();

        /// <summary>What went with the lines, or was written over; and the changes that went with it.</summary>
        public readonly List<Gone> Lost = [];
        public readonly HashSet<string> Took = new(StringComparer.Ordinal);

        /// <summary>The insertions and moves that lost lines at an edge to it: where cells came from, or where they are.</summary>
        public readonly HashSet<string> Cut = new(StringComparer.Ordinal), CutFrom = new(StringComparer.Ordinal);

        /// <summary>The same by their places, as found out where it was taken back later.</summary>
        public readonly HashSet<Place> Within = [], Edged = [];

        /// <summary>The changes that went with it themselves, and all places that are its: gathered once the file is read.</summary>
        public Change[] Taking = [];
        public Place[] Places = [];

        /// <summary>The change that is taken back just now, where this one went with it, and the one that names it there.</summary>
        public Change? With, By;

        public void Gather(List<Change> changes, Dictionary<string, int> places)
        {
            Taking = [.. Took.Where(places.ContainsKey).Select(id => changes[places[id]])];
            Places = [At, .. From == null ? Array.Empty<Place>() : [From], .. Lost.Select(l => l.Place)];
        }

        public bool Moves => Kind is "insert" or "delete" or "move";
    }

    readonly Workbook book;
    readonly Func<int, Worksheet?> sheets;
    readonly Func<XElement, OdsHeld?> content;
    readonly List<Change> changes = [];
    long steps;

    /// <summary>Of which move which change is said to have cut off a line where there was none left; null where that is not known yet.</summary>
    HashSet<(string Move, string By)>? beyond;

    OdsChanges(Workbook book, Func<int, Worksheet?> sheets, Func<XElement, OdsHeld?> content) => (this.book, this.sheets, this.content) = (book, sheets, content);

    /// <summary>The changes of a file, put together as they were made by one user at one time; null where they cannot be told.</summary>
    /// <param name="sheets">The sheet made of a table of the file, by the table's place in it.</param>
    /// <param name="content">What a cell of the history (table:change-track-table-cell) holds, wherever it is.</param>
    /// <param name="records">What makes the records.</param>
    /// <param name="accepted">The numbers of the changes that were accepted.</param>
    public static List<OdsSave>? Read(XElement element, Workbook book, Func<int, Worksheet?> sheets, Func<XElement, OdsHeld?> content, ChangeRecords records, HashSet<int> accepted) =>
        Read(element, new OdsChanges(book, sheets, content), records, accepted);

    static List<OdsSave>? Read(XElement element, OdsChanges reading, ChangeRecords records, HashSet<int> accepted)
    {
        var number = 0;
        foreach (var change in element.Elements())
        {
            if (++number > Most)
                return null;
            if (reading.Of(change) is not { } read)
                continue;
            read.Number = number;
            reading.changes.Add(read);
        }
        if (reading.changes.Count == 0)
            return null;
        reading.Contents(element);
        if (!reading.Back())
            return null;
        if (reading.beyond == null && reading.Beyond() is { Count: > 0 } beyond)
            return Read(element, new OdsChanges(reading.book, reading.sheets, reading.content) { beyond = beyond }, records, accepted);
        return reading.Told(records, accepted);
    }

    /// <summary>
    /// LibreOffice says of each line taken out where cells had been moved from that it cut one of theirs off, also once these had none left: as many as went
    /// to the target were there, the others are none.
    /// </summary>
    HashSet<(string Move, string By)> Beyond()
    {
        var none = new HashSet<(string, string)>();
        var cuts = changes.Where(c => c.Kind == "delete").SelectMany(c => c.CutFrom, (c, id) => (By: c, Move: id)).ToLookup(c => c.Move, c => c.By, StringComparer.Ordinal);
        foreach (var move in changes.Where(c => c.Kind == "move"))
        {
            foreach (var by in cuts[move.Id].Where(c => c.Rows).Reverse().Take(move.From!.Area.Rows - move.At.Area.Rows)
                .Concat(cuts[move.Id].Where(c => !c.Rows).Reverse().Take(move.From.Area.Columns - move.At.Area.Columns)))
                none.Add((move.Id, by.Id));
        }
        return none;
    }

    // ---------------------------------------------------------------- what the file says

    static int? Whole(XElement? element, string name, int least = 0) =>
        int.TryParse((string?)element?.Attribute(OdsNs.XTable + name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) && number >= least ? number : null;

    static Place? Cell(XElement? address)
    {
        if (Whole(address, "column") is { } column && Whole(address, "row") is { } row && new CellRef(row, column) is { IsValid: true } at)
            return new Place(Whole(address, "table") ?? 0, new RangeRef(at));
        // Cells whose lines were all taken out end before they begin.
        return Whole(address, "start-column") is { } left && Whole(address, "start-row") is { } top && new CellRef(top, left).IsValid && Whole(address, "end-column", -1) is { } right && Whole(address, "end-row", -1) is { } bottom
            && right >= left - 1 && bottom >= top - 1 && right < Grid.Columns && bottom < Grid.Rows ? new Place(Whole(address, "start-table") ?? 0, new RangeRef(top, left, bottom, right)) : null;
    }

    Change? Of(XElement element)
    {
        if (element.Name.Namespace != OdsNs.XTable)
            return null;
        Change? change = null;
        switch (element.Name.LocalName)
        {
            case "cell-content-change":
                if (Cell(element.Element(OdsNs.XTable + "cell-address")) is { } cell)
                    change = new Change(element, "cell", cell);
                break;
            case "insertion" or "deletion" when Whole(element, "position") is { } position:
            {
                var (type, count) = ((string?)element.Attribute(OdsNs.XTable + "type"), Math.Max(Whole(element, "count") ?? 1, 1));
                var insert = element.Name.LocalName == "insertion";
                if (type == "table")
                    change = insert ? new Change(element, "sheet", new Place(position, default)) : null;
                else if (position + (long)count <= (type == "row" ? Grid.Rows : Grid.Columns))
                {
                    var lines = type == "row" ? new RangeRef(position, 0, position + count - 1, Grid.Columns - 1) : new RangeRef(0, position, Grid.Rows - 1, position + count - 1);
                    change = new Change(element, insert ? "insert" : "delete", new Place(Whole(element, "table") ?? 0, lines)) { Rows = type == "row" };
                }
                break;
            }
            case "movement":
                if (Cell(element.Element(OdsNs.XTable + "source-range-address")) is { } from && Cell(element.Element(OdsNs.XTable + "target-range-address")) is { } to)
                    change = new Change(element, "move", to) { From = from };
                break;
        }
        if (change == null)
            return null;
        foreach (var gone in element.Elements(OdsNs.XTable + "deletions").Elements().Concat(element.Elements(OdsNs.XTable + "dependencies").Elements(OdsNs.XTable + "cell-content-deletion")))
        {
            if ((string?)gone.Attribute(OdsNs.XTable + "id") is { } id)
                change.Took.Add(id);
        }
        foreach (var cut in element.Elements(OdsNs.XTable + "cut-offs").Elements())
        {
            var id = (string?)cut.Attribute(OdsNs.XTable + "id") ?? "";
            var both = Whole(cut, "position", int.MinValue) ?? 0;
            var move = cut.Name.LocalName == "movement-cut-off";
            if (!move || (Whole(cut, "end-position", int.MinValue) ?? both) != 0)
                change.Cut.Add(id);
            if (move && (Whole(cut, "start-position", int.MinValue) ?? both) != 0 && beyond?.Contains((id, (string?)element.Attribute(OdsNs.XTable + "id") ?? "")) != true)
                change.CutFrom.Add(id);
        }
        return change;
    }

    /// <summary>
    /// What the cells held before and after: a change says what was there before it alone. After it there was what the next change of
    /// the cell says of the time before, else what went with the cell later, else what the cell holds.
    /// </summary>
    void Contents(XElement element)
    {
        var known = changes.Where(c => c.Id.Length > 0).GroupBy(c => c.Id, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        var after = new HashSet<Change>();
        var cells = element.Elements().Where(e => e.Name == OdsNs.XTable + "cell-content-change" && Cell(e.Element(OdsNs.XTable + "cell-address")) != null);
        foreach (var (change, said) in changes.Where(c => c.Kind == "cell").Zip(cells))
        {
            var previous = said.Element(OdsNs.XTable + "previous");
            change.Old = previous?.Element(OdsNs.XTable + "change-track-table-cell") is { } cell ? content(cell) : null;
            if (known.GetValueOrDefault((string?)previous?.Attribute(OdsNs.XTable + "id") ?? "") is { Kind: "cell" } before && before.Number < change.Number)
            {
                change.Before = before;
                if (after.Add(before))
                    before.New = change.Old;
            }
        }
        // The same of the elements that take cells away, in the same order.
        var lines = changes.Where(c => c.Kind == "delete").ToLookup(c => (c.At.Sheet, c.Rows, c.Rows ? c.At.Area.Row : c.At.Area.Column));
        var moves = changes.FindAll(c => c.Kind == "move");
        var lost = new Dictionary<(Change Change, int Sheet, CellRef Cell), int>();
        var placed = new Dictionary<(int Sheet, CellRef Cell), List<(Change Change, string Last, Gone Gone)>>();
        foreach (var said in element.Elements())
        {
            if (known.GetValueOrDefault((string?)said.Attribute(OdsNs.XTable + "id") ?? "") is not { } change)
                continue;
            // Cells that had gone with another change before go with this one too where it takes the place they stand at: these come first.
            var (others, used) = (change.Kind is "delete" or "move", new HashSet<Gone>());
            foreach (var gone in said.Descendants(OdsNs.XTable + "cell-content-deletion"))
            {
                var held = gone.Element(OdsNs.XTable + "change-track-table-cell") is { } cell ? content(cell) : null;
                var name = (string?)gone.Attribute(OdsNs.XTable + "id") ?? "";
                var last = known.GetValueOrDefault(name);
                if (last is { Kind: "cell" } && after.Add(last))
                    last.New = held;
                if ((Cell(gone.Element(OdsNs.XTable + "cell-address")) ?? last?.At) is not { } at)
                    continue;
                if (held == null)
                {
                    others &= last != null;
                    continue;
                }
                var (place, all) = ((at.Sheet, at.Area.First), placed.GetValueOrDefault((at.Sheet, at.Area.First)));
                if ((others || last != null && change.Kind is "delete" or "move") && all?.Find(p => p.Last == (last == null ? "" : name) && p.Gone.Held == held && !used.Contains(p.Gone) && Again(p.Change, p.Gone.Place)) is { Gone: { } same })
                {
                    used.Add(same);
                    (same.Place.Also ??= []).Add(change);
                    continue;
                }
                others &= last != null;
                // Cells that had been moved can be told twice; others stand at one place where lines across them went that parted them.
                var count = lost.GetValueOrDefault((change, at.Sheet, at.Area.First));
                int Out(bool rows) => change.Kind == "delete" && change.Rows == rows ? 1 : 1 + lines[(at.Sheet, rows, rows ? at.Area.Row : at.Area.Column)].Count(c => c.Number > change.Number);
                if (count > 0 && count >= (long)Out(true) * Out(false) && change.Lost.Exists(l => l.Place.Sheet == at.Sheet && l.Place.Area == at.Area && l.Held == held))
                    continue;
                lost[(change, at.Sheet, at.Area.First)] = count + 1;
                var kept = new Gone(new Place(at.Sheet, at.Area), held);
                change.Lost.Add(kept);
                if (all == null)
                    placed[place] = all = [];
                all.Add((change, last == null ? "" : name, kept));
            }

            // Rows take out cells whose columns are out, or that were moved onto others or along with some since.
            bool Again(Change before, Place place) => before != change && (change.Kind == "move" || before.Kind == "move" || before.Rows != change.Rows && place.Also?.Exists(a => a.Kind == "delete" && a.Rows == change.Rows) != true
                || moves.Exists(m => m.Number > before.Number && m.Number < change.Number && m.At.Sheet == place.Sheet));
        }
        // Lines that come back bring what they held, but for cells whose row or column is still out, with those that waited for them.
        var undone = changes.Where(c => c.Undoes.Length > 0).GroupBy(c => c.Undoes, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First().Number, StringComparer.Ordinal);
        var waits = changes.SelectMany(c => c.Lost, (c, l) => (Change: c, Gone: l)).Where(l => l.Gone.Place.Also != null).SelectMany(l => l.Gone.Place.Also!, (l, a) => (Taker: a, l.Change, l.Gone)).ToLookup(l => l.Taker, l => (l.Change, l.Gone));
        foreach (var change in changes.Where(c => c.Kind == "insert" && c.Undoes.Length > 0 && c.Lost.Count == 0))
        {
            if (known.GetValueOrDefault(change.Undoes) is not { Kind: "delete" } gone || gone.Number > change.Number)
                continue;
            bool Out(Change taker) => taker != gone && taker.Number < change.Number && undone.GetValueOrDefault(taker.Id, int.MaxValue) > change.Number;
            foreach (var one in waits[gone].Where(w => !Out(w.Change)).Select(w => w.Gone).Concat(gone.Lost))
            {
                if (one.Place.Also?.Exists(Out) != true)
                    change.Lost.Add(new Gone(new Place(one.Place.Sheet, one.Place.Area) { Also = one.Place.Also?.FindAll(a => a.Number > change.Number) }, one.Held));
            }
        }
        foreach (var change in changes.Where(c => c.Kind == "cell" && !after.Contains(c)))
            change.New = sheets(change.At.Sheet) is { HasCells: true } sheet && LoggedCell.Of(sheet, change.At.Area.Row, change.At.Area.Column) is { } held ? new OdsHeld(held) : null;
    }

    // ---------------------------------------------------------------- how it was when the change was made

    /// <summary>
    /// The changes whose places went with lines that were taken out. Of the changes of a cell the file names the last alone: the others went with it. Of
    /// lines taken out one after the other at one place each names the one before it: what that had taken went as well. What came later than the
    /// change only stands before it now. Each is marked with it and with the change that names it: a list for each of thousands of changes that went
    /// one with the other would be the work of minutes.
    /// </summary>
    List<Change> Taken(Change change)
    {
        var taken = new List<Change>();
        var open = new Stack<Change>();
        void Take(Change? one, Change by)
        {
            steps++;
            if (one == null || one.Number >= change.Number || one.With == change)
                return;
            (one.With, one.By) = (change, by);
            taken.Add(one);
            open.Push(one);
        }
        void Names(Change one)
        {
            foreach (var named in one.Taking)
                Take(named, one);
        }
        Names(change);
        while (open.TryPop(out var last) && steps < MostSteps)
        {
            Take(last.Before, last.By!);
            Names(last);
        }
        return taken;
    }

    /// <summary>Takes the changes that moved cells back for all before them; false where that is too much.</summary>
    bool Back()
    {
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < changes.Count; i++)
            places.TryAdd(changes[i].Id, i);
        foreach (var change in changes)
            change.Gather(changes, places);
        for (var i = changes.Count - 1; i > 0; i--)
        {
            var later = changes[i];
            if (!later.Moves)
                continue;
            // What it takes back had taken these: they are there again.
            var which = later.Undoes.Length > 0 ? places.GetValueOrDefault(later.Undoes, i) : i;
            var undone = which < i ? changes[which] : null;
            for (var k = 0; undone != null && k < which; k++)
            {
                foreach (var place in changes[k].Places)
                {
                    var ground = later.Kind == "move" ? later.From! : later.At;
                    if (place.Sheet != ground.Sheet || later.Kind == "delete" || !ground.Area.Intersects(place.Area))
                        continue;
                    if (ground.Area.Contains(place.Area))
                        undone.Within.Add(place);
                    else if (later.Kind == "insert")
                        undone.Edged.Add(place);
                }
            }
            var taken = Taken(later);
            var rewriter = Edit(later) is { } edit ? new ReferenceRewriter(book, edit) : null;
            for (var k = 0; k < i; k++)
            {
                var earlier = changes[k];
                if (++steps > MostSteps)
                    return false;
                var (old, now) = (earlier.At, earlier.At.Area);
                var by = earlier.With == later ? earlier.By : null;
                // One that takes a change back leaves that where it was, and what else takes it back.
                if (later.Undoes.Length == 0 || earlier.Id != later.Undoes && earlier.Undoes != later.Undoes)
                {
                    foreach (var place in earlier.Places)
                    {
                        steps++;
                        // Where cells were moved from and to stays when those there are moved on.
                        if (later.Kind == "move" && earlier.Kind == "move" && (ReferenceEquals(place, old) || ReferenceEquals(place, earlier.From)))
                            continue;
                        var cut = later.Edged.Contains(place) || ReferenceEquals(place, old) && later.Cut.Contains(earlier.Id) || ReferenceEquals(place, earlier.From) && later.CutFrom.Contains(earlier.Id);
                        // Where cells came from can have gone altogether with lines that stood before these.
                        var none = later.Kind == "delete" && (later.Rows ? place.Area.Rows : place.Area.Columns) < 1;
                        var away = later.Within.Contains(place) || place.Also?.Exists(a => a == later || a.With == later && At(place, a, a.At.Area)) == true
                            || by != null && !ReferenceEquals(place, earlier.From) && (ReferenceEquals(place, old) ? by == later || At(place, by, by.At.Area) : earlier.Kind == "delete" ? At(place, earlier, now) : At(place, by, by.At.Area))
                            || none && ReferenceEquals(place, earlier.From) && taken.Exists(a => a.CutFrom.Contains(earlier.Id));
                        place.Area = Back(place, later, away, cut);
                    }
                }
                if (rewriter == null)
                    continue;
                earlier.Old = Back(rewriter, earlier.Old, old.Sheet, now, old.Area);
                earlier.New = Back(rewriter, earlier.New, old.Sheet, now, old.Area);
                foreach (var gone in earlier.Lost)
                    gone.Held = Back(rewriter, gone.Held, gone.Place.Sheet, gone.Place.Area, gone.Place.Area);
            }
        }
        return true;

        // What had gone with lines can have been moved along with others since: it is not where these were.
        static bool At(Place place, Change gone, RangeRef lines) => gone.Kind != "delete" || (gone.Rows ? place.Area.Row >= lines.Row && place.Area.Row <= lines.LastRow : place.Area.Column >= lines.Column && place.Area.Column <= lines.LastColumn);
    }

    /// <summary>The edit that takes a change back, for the formulas of those before it; null where one of its sheets is not there.</summary>
    CellEdit? Edit(Change change)
    {
        if (sheets(change.At.Sheet) is not { } sheet)
            return null;
        var area = change.At.Area;
        return change.Kind switch
        {
            "move" => sheets(change.From!.Sheet) is { } source ? new BlockMove(sheet, area, source, change.From.Area.First) : null,
            _ => new LineEdit(sheet, change.Rows, change.Kind == "delete", change.Rows ? area.Row : area.Column, change.Rows ? area.Rows : area.Columns, 0, (change.Rows ? Grid.Columns : Grid.Rows) - 1),
        };
    }

    OdsHeld? Back(ReferenceRewriter rewriter, OdsHeld? held, int sheet, RangeRef now, RangeRef then)
    {
        if (held is not { Before: null, Cell: { Formula: { } formula } cell } || sheets(sheet) is not { } holder || FormulaParser.TryParse(formula, now.Row, now.Column) is not { } parsed)
            return held;
        // Null says that its parts stay as they are, counted from the cell: they read otherwise where that one is another.
        var moved = rewriter.Cell(parsed, holder, now.Row, now.Column, holder, then.Row, then.Column);
        return moved == null && now.First == then.First ? held : new OdsHeld(cell with { Formula = FormulaWriter.Write(moved ?? parsed, then.Row, then.Column) });
    }

    /// <summary>Where cells were before a change that came after them.</summary>
    /// <param name="taken">Whether the change took them away: they stand where it is.</param>
    /// <param name="cut">Whether it took the last of them.</param>
    static RangeRef Back(Place place, Change change, bool taken, bool cut)
    {
        var area = place.Area;
        if (change.Kind == "move")
        {
            var (to, from) = (change.At, change.From!);
            if (taken || place.Sheet != to.Sheet || !to.Area.Contains(area) || from.Sheet != to.Sheet)
                return area;
            var (down, right) = (from.Area.Row - to.Area.Row, from.Area.Column - to.Area.Column);
            return new RangeRef(area.Row + down, area.Column + right, area.LastRow + down, area.LastColumn + right);
        }
        if (place.Sheet != change.At.Sheet)
            return area;
        var lines = change.At.Area;
        var (at, count, last) = change.Rows ? (lines.Row, lines.Rows, Grid.Rows - 1) : (lines.Column, lines.Columns, Grid.Columns - 1);
        var (first, end) = change.Rows ? (area.Row, area.LastRow) : (area.Column, area.LastColumn);
        if (first == 0 && end == last)
            return area;
        if (taken && change.Undoes.Length > 0 && change.Kind == "delete")
            return area;
        if (taken && !cut)
        {
            var size = Math.Min(end - first, count - 1);
            first = Math.Clamp(first, at, at + count - 1 - size);
            return change.Rows ? area with { Row = first, LastRow = first + size } : area with { Column = first, LastColumn = first + size };
        }
        // Of what lost all its lines there is a place alone, until some come back.
        var none = end < first;
        if (change.Kind == "insert")
            (first, end) = (first >= at + count ? first - count : Math.Min(first, at), end >= at + count ? end - count : Math.Min(end, Math.Max(at - 1, Math.Min(first, at))));
        else
            (first, end) = (first >= at && !(cut && first == at) ? first + count : first, end >= at || cut && end == at - 1 ? end + count : end);
        (first, end) = none && !cut ? (Math.Min(first, last), Math.Min(first, last) - 1) : (Math.Min(first, last), Math.Clamp(end, Math.Min(first, last), last));
        return change.Rows ? area with { Row = first, LastRow = end } : area with { Column = first, LastColumn = end };
    }

    // ---------------------------------------------------------------- as a history tells it

    List<OdsSave> Told(ChangeRecords records, HashSet<int> accepted)
    {
        var saves = new List<OdsSave>();
        var numbers = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < changes.Count; i++)
        {
            var change = changes[i];
            numbers.TryAdd(change.Id, change.Number);
            if (sheets(change.At.Sheet) is not { } sheet || Record(records, change, sheet, change.Number) is not { } record)
                continue;
            if (saves.Count == 0 || saves[^1].User != change.User || saves[^1].Time != change.Time)
                saves.Add(new OdsSave(change.User, change.Time, []));
            saves[^1].Records.Add(record);
            if (numbers.TryGetValue(change.Undoes, out var undone))
                saves[^1].Records.Add(records.Undone(undone, sheet));
            if (change.State == "accepted")
                accepted.Add(change.Number);
        }
        return saves;
    }

    XElement? Record(ChangeRecords records, Change change, Worksheet sheet, int number)
    {
        var undoes = change.Undoes.Length > 0;
        var area = change.At.Area;
        switch (change.Kind)
        {
            case "cell":
                return records.Cell(number, sheet, area.First, change.Old?.Then, change.New?.Then, null, undoes);
            case "sheet":
                return records.Added(number, sheet, sheet.Name, change.At.Sheet);
            case "move":
                if (sheets(change.From!.Sheet) is not { } source || change.From.Area is { Rows: < 1 } or { Columns: < 1 } || area is { Rows: < 1 } or { Columns: < 1 })
                    return null;
                var move = records.Move(number, new BlockMove(source, change.From.Area, sheet, area.First), undoes);
                move.Add(Unnamed(records, change), Lost(records, change));
                return move;
            default:
                var lines = records.Lines(number, new LineEdit(sheet, change.Rows, change.Kind == "insert", change.Rows ? area.Row : area.Column, change.Rows ? area.Rows : area.Columns, 0,
                    (change.Rows ? Grid.Columns : Grid.Rows) - 1), undoes);
                lines.Add(Unnamed(records, change), Lost(records, change));
                return lines;
        }
    }

    IEnumerable<XElement> Unnamed(ChangeRecords records, Change change)
    {
        foreach (var said in change.Undo)
        {
            var sheet = int.TryParse((string?)said.Attribute("table"), NumberStyles.None, CultureInfo.InvariantCulture, out var place) ? sheets(place) : null;
            yield return new XElement(records.Main + "undo", said.Attributes().Where(a => a.Name.Namespace == XNamespace.None && a.Name != "table" && a.Name != "sId"), sheet != null ? new XAttribute("sId", records.Number(sheet)) : null);
        }
    }

    IEnumerable<XElement> Lost(ChangeRecords records, Change change)
    {
        foreach (var gone in change.Lost)
        {
            if (gone.Held is { } held && sheets(gone.Place.Sheet) is { } sheet)
                yield return records.Held(sheet, held.Then with { Cell = gone.Place.Area.First });
        }
    }
}
