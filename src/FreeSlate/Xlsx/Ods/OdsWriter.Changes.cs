using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Sharing;
using FreeSlate.Xlsx.Xlsb;
using Entry = FreeSlate.Xlsx.Sharing.ChangeHistory.Entry;
using Spot = FreeSlate.Xlsx.Sharing.ChangeHistory.Spot;

namespace FreeSlate.Xlsx.Ods;

// The changes a shared workbook keeps, as those of a spreadsheet (table:tracked-changes). Both keep the same: cells with what they held before, rows and columns put in and taken
// out, cells moved, sheets added; that a sheet or a name was changed the format has no words for. Its places and formulas are those of now, not those of the time of the change:
// which cells a formula named that are out by now is said in elements of our own, which others pass over.
sealed partial class OdsWriter
{
    /// <summary>The changes the format has words for.</summary>
    static bool Kept(Entry entry) => entry.Record.Id > 0 && entry.Sheet != null
        && entry.Kind is TrackedChangeKind.Cell or TrackedChangeKind.RowsInserted or TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsInserted or TrackedChangeKind.ColumnsDeleted
            or TrackedChangeKind.CellsMoved or TrackedChangeKind.SheetAdded;

    void Changes()
    {
        if (book.ToldHistory() is not { } history)
            return;
        // That a password is asked for to end the keeping of changes stands in the settings: the merge has to know.
        body.Start("table:tracked-changes").Attr("table:track-changes", "true").Attr("table:protected", told != null && book.IsSharingProtected ? "true" : null);
        var entries = history.Entries.Where(Kept).ToList();
        var known = new Dictionary<int, Entry>();
        foreach (var entry in entries)
            known.TryAdd(entry.Record.Id, entry);
        var last = new Dictionary<Spot, Entry>();
        var lost = new Lost(history, known, last);
        for (var i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            var id = entry.Record.Id;
            body.Start(entry.Kind switch
            {
                TrackedChangeKind.Cell => "table:cell-content-change",
                TrackedChangeKind.CellsMoved => "table:movement",
                TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted => "table:deletion",
                _ => "table:insertion",
            }).Attr("table:id", Named(id));
            if (history.Settled.Contains(id) || entry.Reviewed)
                body.Attr("table:acceptance-state", history.Settled.Contains(id) ? "rejected" : "accepted");
            var undone = entry.Record.Undoes && entry.Losing.Find(known.ContainsKey) is > 0 and var losing ? known[losing] : null;
            if (undone != null)
                body.Attr("table:rejecting-change-id", Named(undone.Record.Id));
            var spot = entry.Spots.Count > 0 ? entry.Spots[0] : null;
            switch (entry.Kind)
            {
                case TrackedChangeKind.Cell:
                    var (on, at) = lost.Changed(entry);
                    Cell(on, at);
                    Made(entry);
                    body.Start("table:previous");
                    var before = last.GetValueOrDefault(spot!);
                    if (before != null)
                        body.Attr("table:id", Named(before.Record.Id));
                    last[spot!] = entry;
                    // One that takes another back does not say what it found there.
                    Held(on, at, spot!, before != null && entry.Record.Undoes && entry.Old == ChangeHistory.Content.Nothing ? before.New : entry.Old);
                    body.End();
                    break;
                case TrackedChangeKind.CellsMoved:
                    Range("table:source-range-address", entry.From!, n => known.GetValueOrDefault(n)?.Kind);
                    Range("table:target-range-address", spot!, n => known.GetValueOrDefault(n)?.Kind);
                    Made(entry);
                    Depending(entry);
                    Went(lost, entry, null);
                    Unnamed(entry);
                    break;
                case TrackedChangeKind.SheetAdded:
                    body.Attr("table:type", "table").Attr("table:position", Number(entry.Sheet!.Index));
                    Made(entry);
                    break;
                default:
                    var rows = entry.Kind is TrackedChangeKind.RowsInserted or TrackedChangeKind.RowsDeleted;
                    var insert = entry.Kind is TrackedChangeKind.RowsInserted or TrackedChangeKind.ColumnsInserted;
                    var area = spot!.Area;
                    body.Attr("table:type", rows ? "row" : "column").Attr("table:position", Number(rows ? area.Row : area.Column));
                    if (insert && !spot.Gone && (rows ? area.Rows : area.Columns) is > 1 and var count)
                        body.Attr("table:count", Number(count));
                    body.Attr("table:table", Number(spot.Sheet.Index));
                    // Lines taken out together are one change each, the first of which says how many they are.
                    var with = i > 0 && Together(entries[i - 1], entry) ? entries[i - 1] : null;
                    if (!insert && with == null)
                    {
                        var several = 1;
                        while (i + several < entries.Count && Together(entries[i + several - 1], entries[i + several]))
                            several++;
                        if (several > 1)
                            body.Attr("table:multi-deletion-spanned", Number(several));
                    }
                    Made(entry);
                    Depending(entry);
                    // Lines that come back bring what they held: that is said of the change that had taken them out.
                    if (!insert || undone == null)
                        Went(lost, entry, with);
                    if (!insert)
                    {
                        Cut(entry);
                        Unnamed(entry);
                    }
                    break;
            }
            body.End();
        }
        body.End();

        void Depending(Entry entry)
        {
            if (entry.Within?.Where(e => known.ContainsKey(e.Record.Id)).ToList() is not { Count: > 0 } later)
                return;
            body.Start("table:dependencies");
            foreach (var one in later)
                body.Start("table:dependency").Attr("table:id", Named(one.Record.Id)).End();
            body.End();
        }

        // The references formulas lost to it, as a log keeps them: with the places of then.
        void Unnamed(Entry entry)
        {
            foreach (var element in entry.Record.Element.Elements(entry.Record.Element.Name.Namespace + "undo"))
            {
                if (LostReference.Read(element, history.Sheets) is not { } lost)
                    continue;
                body.Start("fs:undo").Attr("xmlns:fs", Docx.Wml.Own.NamespaceName);
                foreach (var attribute in element.Attributes().Where(a => a.Name.Namespace == XNamespace.None && a.Name != "sId"))
                    body.Attr(attribute.Name.LocalName, attribute.Value);
                if (lost.Sheet != null)
                    body.Attr("table", Number(lost.Sheet.Index));
                body.End();
            }
        }

        // Lines at an edge of others that had been put in, or of cells that had been moved, are cut off them: from the front (1) or from the end (-1).
        void Cut(Entry entry)
        {
            var (rows, line, id) = (entry.Kind == TrackedChangeKind.RowsDeleted, entry.Lines, entry.Record.Id);
            int Edge(RangeRef area) => (rows ? line.Row <= area.Row : line.Column <= area.Column) ? 1 : (rows ? line.LastRow >= area.LastRow : line.LastColumn >= area.LastColumn) ? -1 : 0;
            var edges = new Dictionary<int, (int From, int At)>();
            foreach (var (spot, before) in entry.Cut ?? [])
            {
                if (spot.Owner == 0 || !known.TryGetValue(spot.Owner, out var owner) || Edge(before) is not (not 0 and var edge) || owner.Kind is TrackedChangeKind.Cell or TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted)
                    continue;
                var both = edges.GetValueOrDefault(spot.Owner);
                edges[spot.Owner] = ReferenceEquals(spot, owner.From) ? both with { From = edge } : both with { At = edge };
            }
            // Where cells came from can go altogether, and the cells are still there.
            foreach (var move in entries.Where(e => e.From is { } from && (from.Taken == id || from.Crossed == id)))
                edges[move.Record.Id] = edges.GetValueOrDefault(move.Record.Id) with { From = 1 };
            if (edges.Count == 0)
                return;
            body.Start("table:cut-offs");
            foreach (var (owner, (from, at)) in edges.OrderBy(e => e.Key))
            {
                var moved = known[owner].Kind == TrackedChangeKind.CellsMoved;
                body.Start(moved ? "table:movement-cut-off" : "table:insertion-cut-off").Attr("table:id", Named(owner));
                if (!moved || from == at)
                    body.Attr("table:position", Number(at));
                else
                    body.Attr("table:start-position", Number(from)).Attr("table:end-position", Number(at));
                body.End();
            }
            body.End();
        }
    }

    static string Named(int id) => "ct" + Number(id);

    static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);

    /// <summary>Whether two changes that follow each other took out lines in one go: the same lines of a sheet, by one user at one time.</summary>
    static bool Together(Entry one, Entry next) => one.Kind == next.Kind && one.Kind is TrackedChangeKind.RowsDeleted or TrackedChangeKind.ColumnsDeleted && ReferenceEquals(one.Record.Save, next.Record.Save)
        && ReferenceEquals(one.Sheet, next.Sheet) && one.Lines == next.Lines && next.Record.Id == one.Record.Id + 1 && !next.Record.Undoes;

    /// <summary>Who made a change, and when.</summary>
    void Made(Entry entry) => body.Start("office:change-info").Start("dc:creator").Text(Clean(entry.Record.Save.User)).End()
        .Start("dc:date").Text(entry.Record.Save.Time.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)).End().End();

    void Cell(Worksheet sheet, CellRef at) => body.Start("table:cell-address").Attr("table:column", Number(at.Column)).Attr("table:row", Number(at.Row)).Attr("table:table", Number(sheet.Index)).End();

    void Range(string name, Spot spot, Func<int, TrackedChangeKind?> taker)
    {
        var (area, table) = (spot.Area, Number(spot.Sheet.Index));
        // Cells whose lines were all taken out since are none.
        foreach (var gone in name == "table:source-range-address" && spot.Gone ? new[] { spot.Taken, spot.Crossed } : [])
            area = taker(gone) switch { TrackedChangeKind.RowsDeleted => area with { LastRow = area.Row - 1 }, TrackedChangeKind.ColumnsDeleted => area with { LastColumn = area.Column - 1 }, _ => area };
        body.Start(name);
        if (area.IsSingleCell)
            body.Attr("table:column", Number(area.Column)).Attr("table:row", Number(area.Row)).Attr("table:table", table);
        else
        {
            body.Attr("table:start-column", Number(area.Column)).Attr("table:start-row", Number(area.Row)).Attr("table:start-table", table)
                .Attr("table:end-column", Number(area.LastColumn)).Attr("table:end-row", Number(area.LastRow)).Attr("table:end-table", table);
        }
        body.End();
    }

    /// <summary>A cell that was lost, with its last change before that; null where it had none.</summary>
    readonly record struct Loss(Worksheet Sheet, ChangeHistory.Kept Cell, Entry? Last);

    /// <summary>What the changes took away that have been written so far.</summary>
    /// <param name="last">The last change of each cell.</param>
    sealed class Lost(ChangeHistory history, Dictionary<int, Entry> known, Dictionary<Spot, Entry> last)
    {
        public readonly ChangeHistory History = history;
        public readonly Dictionary<int, Entry> Known = known;
        public readonly Dictionary<Spot, Entry> Last = last;

        /// <summary>The cells that are out by an earlier change as well, by the ones that have them out besides.</summary>
        public readonly Dictionary<Entry, List<Loss>> Again = [];

        /// <summary>What was lost by where it is said to be.</summary>
        public readonly Dictionary<(Worksheet Sheet, CellRef Cell), List<ChangeHistory.Kept>> Placed = [];

        /// <summary>The last change of a cell a change took out, by where the cell was then.</summary>
        public readonly Dictionary<(Entry Change, CellRef At), (Entry Last, bool Back)> Taken = [];

        /// <summary>The changes of cells that are out by a change.</summary>
        public readonly Dictionary<Entry, List<Entry>> Gone = [];

        /// <summary>Where a cell is said to be that was changed.</summary>
        public (Worksheet Sheet, CellRef At) Changed(Entry entry)
        {
            var spot = entry.Spots[0];
            if (History.Stands(entry) is not { } stands)
            {
                // It went with lines a rejection took out.
                foreach (var id in spot.Under ?? [])
                {
                    if (Known.TryGetValue(id, out var taker))
                        Note(taker, entry);
                }
                if (spot.Gone && Known.TryGetValue(spot.Taken, out var by))
                    Note(by, entry);
                return (spot.Sheet, spot.Area.First);
            }
            foreach (var taking in stands.Takers)
            {
                if (!taking.Again)
                    Taken[(taking.Change, taking.At)] = (entry, taking.Back);
                if (!taking.Back)
                    Note(taking.Change, entry);
            }
            return (stands.Sheet, stands.Cell);
        }

        void Note(Entry taker, Entry entry)
        {
            if (!Gone.TryGetValue(taker, out var list))
                Gone[taker] = list = [];
            if (!list.Contains(entry))
                list.Add(entry);
        }
    }

    /// <summary>
    /// What went with lines that were taken out, or was written over by cells moved there: other changes, and the cells with what they held. Cells that had gone with
    /// another change before go with this one too where it takes the place they stand at: they come first (measured with LibreOffice).
    /// </summary>
    /// <param name="with">The change before it, where both took out lines together.</param>
    void Went(Lost lost, Entry entry, Entry? with)
    {
        var (history, known, id) = (lost.History, lost.Known, entry.Record.Id);
        bool Gone(Spot spot) => spot.Taken == id && spot.Owner != id || spot.Crossed == id || spot.Under?.Contains(id) == true;
        var taken = history.Entries.TakeWhile(e => e != entry).Where(e => e != with && e.Kind != TrackedChangeKind.Cell && known.ContainsKey(e.Record.Id) && e.Spots.Exists(Gone)).ToList();
        // Lines that are out at one place name each the one that stood before them, which can have been taken out later.
        if (history.Ahead(entry) is { } ahead && ahead != with && known.ContainsKey(ahead.Record.Id) && !taken.Contains(ahead))
            taken.Add(ahead);
        lost.Again.Remove(entry, out var again);
        lost.Gone.Remove(entry, out var changed);
        var own = history.Gone(entry).ToList();
        if (with == null && taken.Count == 0 && again == null && own.Count == 0 && changed == null)
            return;
        var told = new HashSet<Entry>();
        body.Start("table:deletions");
        if (with != null)
            body.Start("table:change-deletion").Attr("table:id", Named(with.Record.Id)).End();
        foreach (var one in taken)
            body.Start("table:change-deletion").Attr("table:id", Named(one.Record.Id)).End();
        foreach (var loss in again ?? [])
            Tell(loss);
        // One without contents says that those of its own begin, where the first of these could be taken for one of the others.
        if (own.Count > 0 && lost.Placed.TryGetValue((own[0].Stands.Sheet, own[0].Stands.Cell), out var there) && there.Exists(k => Alike(k.Held!, own[0].Cell.Held!)))
        {
            body.Start("table:cell-content-deletion");
            Cell(own[0].Stands.Sheet, own[0].Stands.Cell);
            body.Start("table:change-track-table-cell").End().End();
        }
        foreach (var (kept, was, stands) in own)
        {
            // Of one that is there again its place is said alone.
            var last = lost.Taken.GetValueOrDefault((entry, was));
            Tell(new Loss(stands.Sheet, kept, last.Back ? null : last.Last));
            foreach (var taking in stands.Takers.TakeWhile(t => t.Again))
            {
                if (taking.Back)
                    continue;
                if (!lost.Again.TryGetValue(taking.Change, out var list))
                    lost.Again[taking.Change] = list = [];
                list.Add(new Loss(stands.Sheet, kept, last.Last));
            }
            var place = (stands.Sheet, stands.Cell);
            if (!lost.Placed.TryGetValue(place, out var all))
                lost.Placed[place] = all = [];
            all.Add(kept);
        }
        // Cells that had been emptied go too.
        foreach (var one in (changed ?? []).Where(c => !told.Contains(c) && lost.Last[c.Spots[0]] == c).OrderBy(c => c.Index))
        {
            body.Start("table:cell-content-deletion").Attr("table:id", Named(one.Record.Id));
            var spot = one.Spots[0];
            Held(spot.Sheet, spot.Area.First, spot, one.New);
            body.End();
        }
        body.End();

        // The last change of the cell is named instead of its place.
        void Tell(Loss loss)
        {
            var kept = loss.Cell;
            body.Start("table:cell-content-deletion");
            if (loss.Last is { } last && told.Add(last))
                body.Attr("table:id", Named(last.Record.Id));
            else
                Cell(loss.Sheet, kept.Cell);
            Held(loss.Sheet, kept.Cell, kept.Held!.Value, kept.Formula?.Text ?? kept.Held.Formula, kept.Held.Cell, kept.Formula);
            body.End();
        }

        static bool Alike(LoggedCell one, LoggedCell other) => one.Value.Equals(other.Value) && one.Formula == null == (other.Formula == null);
    }

    void Held(Worksheet sheet, CellRef at, Spot spot, ChangeHistory.Content content) => Held(sheet, at, content.Value, content.Parts?.Text ?? content.Formula, content.Parts?.Home ?? spot.Area.First, content.Parts);

    /// <summary>What a cell held (table:change-track-table-cell).</summary>
    /// <param name="home">The cell the formula's references count from.</param>
    /// <param name="parts">The formula in the history, which may have lost cells it named: then what it read before is said besides.</param>
    void Held(Worksheet sheet, CellRef at, CellValue value, string? formula, CellRef home, ChangeHistory.Written? parts)
    {
        body.Start("table:change-track-table-cell");
        if (formula != null && OdsFormulaWriter.Write(book, sheet, formula, home.Row, home.Column) is { } written)
        {
            body.Attr("table:cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(at))).Attr("table:formula", "of:=" + written);
            if (parts is { Lost: true })
                body.Start("fs:formula").Attr("xmlns:fs", Docx.Wml.Own.NamespaceName).Text(Clean(parts.Before)).End();
            body.End();
            return;
        }
        switch (value.Kind)
        {
            case ValueKind.Number:
                body.Attr("office:value-type", "float").Attr("office:value", value.Number.ToString("R", CultureInfo.InvariantCulture));
                break;
            case ValueKind.Logical:
                body.Attr("office:value-type", "boolean").Attr("office:boolean-value", value.Logical ? "true" : "false");
                break;
            case ValueKind.Text or ValueKind.Error:
                body.Attr("office:value-type", "string");
                foreach (var line in Clean(value.Kind == ValueKind.Error ? value.Error.Text() : value.Text).Split('\n'))
                {
                    body.Start("text:p");
                    Characters(body, line);
                    body.End();
                }
                break;
        }
        body.End();
    }
}
