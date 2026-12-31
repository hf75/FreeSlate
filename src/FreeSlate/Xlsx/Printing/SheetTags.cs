using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

/// <summary>A cell whose text a page has drawn, as the owner of a tag (see TagKey).</summary>
sealed record SheetCell(Worksheet Sheet, int Row, int Column);

/// <summary>
/// The structure of a workbook for the tags of its PDF (ISO 32000, 14.8), much as Excel's own PDF has it (measured with the workbooks of
/// tests/corpus/xlsx/print): a part for each sheet, in it a table for every region of cells that touch each other, then the objects over the
/// cells. Other than in Excel's, a cell alone is a paragraph, the header row of a table (<see cref="Table"/>) consists of heads, and what a text
/// shows on a second page, a repeated title, a merged cell's part or what flows on from another page, only decorates that.
/// </summary>
sealed class SheetTags(Workbook book) : ITagSource
{
    /// <summary>What stands on a page beside its cells: an object with its description, or something with a text.</summary>
    sealed record Beside(object Owner, string? Words, bool Text);

    readonly List<(Worksheet Sheet, List<Beside> Others)> sheets = [];
    readonly HashSet<object> known = [];

    public string? Language => book.Culture.Name is { Length: > 0 } name ? name : null;

    /// <summary>The sheet the pages painted next are of.</summary>
    public void Begin(Worksheet sheet) => sheets.Add((sheet, []));

    /// <summary>An object of a page: what it says where it is said to show something, or its text.</summary>
    public TagKey Meet(XElement shape)
    {
        if (Decorates(shape))
            return TagKey.Decoration;
        var words = SlideTags.Description(shape) ?? (sheets[^1].Sheet.DrawingPart is { } part ? DiagramWords.Of(shape, book.Package, part, p => book.Parts.Find(p)) : null);
        if (known.Add(shape))
            sheets[^1].Others.Add(new(shape, words, words == null && shape.Descendants(Ns.A + "t").Any(t => !string.IsNullOrWhiteSpace(t.Value))));
        return new TagKey(shape) { Says = words };
    }

    /// <summary>A text beside the cells: a note.</summary>
    public TagKey Note(object owner)
    {
        if (known.Add(owner))
            sheets[^1].Others.Add(new(owner, null, true));
        return new TagKey(owner);
    }

    static bool Decorates(XElement shape) => shape.Descendants().Any(d => d.Name.LocalName == "decorative" && d.Bool("val") != false);

    public IEnumerable<TagNode> Structure(DrawnTags drawn)
    {
        var cells = drawn.Owners.OfType<SheetCell>().GroupBy(c => c.Sheet).ToDictionary(g => g.Key, g => g.OrderBy(c => c.Row).ThenBy(c => c.Column).ToList());
        foreach (var (sheet, others) in sheets)
        {
            var part = new TagNode("Part") { Title = sheet.Name };
            if (cells.Remove(sheet, out var own))
            {
                foreach (var region in Regions(sheet, own))
                    part.Kids.Add(Region(sheet, region, drawn));
            }
            foreach (var other in others)
                part.Kids.Add(new TagNode(other.Text ? "P" : "Figure") { Alternative = other.Words, Owner = other.Owner }.With(drawn.Take(other.Owner)));
            yield return part;
        }
    }

    /// <summary>What a cell says: its text where it is drawn first.</summary>
    static List<object> Said(SheetCell cell, DrawnTags drawn)
    {
        var all = drawn.Take(cell);
        // What flows in from another page stands there where the cell is.
        var pieces = all.Any(p => p.Key.Number == 0) ? all.Where(p => p.Key.Number == 0).ToList() : all;
        return pieces.Count == 0 ? [] : [.. pieces.Where(p => p.Page == pieces[0].Page)];
    }

    /// <summary>The cells that touch each other, at their corners too and merged ones with all their room, region by region from the top left; each in their order.</summary>
    static List<List<SheetCell>> Regions(Worksheet sheet, List<SheetCell> cells)
    {
        // Each cell leads to another one of its region, the first of all to itself.
        var leads = Enumerable.Range(0, cells.Count).ToArray();
        int First(int i)
        {
            while (leads[i] != i)
                i = leads[i] = leads[leads[i]];
            return i;
        }
        // What each row holds from the cells above it and its own, by its columns.
        var above = new List<(int From, int To, int LastRow, int Cell)>();
        for (int i = 0, row = -1; i < cells.Count;)
        {
            row = cells[i].Row;
            var here = above.FindAll(a => a.LastRow >= row);
            var own = here.Count;
            for (; i < cells.Count && cells[i].Row == row; i++)
            {
                var range = sheet.MergedAt(row, cells[i].Column) ?? new RangeRef(new CellRef(row, cells[i].Column));
                here.Add((range.Column, range.LastColumn, range.LastRow, i));
            }
            // Those that touch are neighbors by their columns, in this row and the last one that is right above it.
            var near = above.FindAll(a => a.LastRow >= row - 1);
            here.Sort();
            near.Sort();
            for (var k = 1; k < here.Count; k++)
                Join(here[k - 1], here[k]);
            for (int k = 0, n = 0; k < here.Count; k++)
            {
                while (n < near.Count && near[n].To + 1 < here[k].From)
                    n++;
                for (var m = n; m < near.Count && near[m].From <= here[k].To + 1; m++)
                    Join(near[m], here[k]);
            }
            above = here;
        }
        var regions = new Dictionary<int, List<SheetCell>>();
        for (var i = 0; i < cells.Count; i++)
        {
            if (!regions.TryGetValue(First(i), out var region))
                regions.Add(First(i), region = []);
            region.Add(cells[i]);
        }
        return [.. regions.Values];

        void Join((int From, int To, int LastRow, int Cell) one, (int From, int To, int LastRow, int Cell) other)
        {
            if (other.From > one.To + 1 || one.From > other.To + 1)
                return;
            var (a, b) = (First(one.Cell), First(other.Cell));
            (leads[Math.Max(a, b)], leads[Math.Min(a, b)]) = (Math.Min(a, b), Math.Min(a, b));
        }
    }

    static TagNode Region(Worksheet sheet, List<SheetCell> cells, DrawnTags drawn)
    {
        if (cells is [var only])
            return new TagNode("P") { Owner = only }.With(Said(only, drawn));
        var table = new TagNode("Table");
        var places = cells.ConvertAll(c => sheet.MergedAt(c.Row, c.Column) is { } merged && merged.Row == c.Row && merged.Column == c.Column ? merged : new RangeRef(new CellRef(c.Row, c.Column)));
        var (first, end) = (places.Min(p => p.Column), places.Max(p => p.LastColumn) + 1);
        // A row in which no cell says anything is none: merged ones take only the others.
        var rows = cells.Select(c => c.Row).Distinct().ToList();
        int Above(int row) => rows.BinarySearch(row) is var place && place < 0 ? ~place : place;
        var heads = sheet.Tables.Where(t => t.HeaderRows > 0).Select(t => t.Range).ToList();
        // The merged cells that reach down into the row, by their columns.
        var reaching = new List<RangeRef>();
        for (var i = 0; i < cells.Count;)
        {
            var (row, at, line) = (cells[i].Row, first, new TagNode("TR"));
            reaching.RemoveAll(r => r.LastRow < row);
            reaching.Sort((a, b) => a.Column.CompareTo(b.Column));
            var into = reaching.ToList();
            for (; i < cells.Count && cells[i].Row == row; i++)
            {
                var (cell, place) = (cells[i], places[i]);
                Empty(cell.Column);
                // A cell in the room of a merged one is none of its own; nothing that is drawn gets lost.
                if (cell.Column < at)
                {
                    if (line.Kids.Count > 0)
                        ((TagNode)line.Kids[^1]).With(Said(cell, drawn));
                    continue;
                }
                var head = heads.Exists(h => h.Row == row && cell.Column >= h.Column && cell.Column <= h.LastColumn);
                line.Kids.Add(new TagNode(head ? "TH" : "TD")
                {
                    Owner = cell, Scope = head ? "Column" : null, ColumnSpan = place.LastColumn - place.Column + 1, RowSpan = Above(place.LastRow + 1) - Above(row),
                }.With(Said(cell, drawn)));
                at = place.LastColumn + 1;
                if (place.LastRow > row)
                    reaching.Add(place);
            }
            Empty(end);
            table.Kids.Add(line);

            // One for all the room that no cell takes before a column.
            void Empty(int until)
            {
                foreach (var range in into)
                {
                    if (range.Column >= until)
                        break;
                    Room(range.Column);
                    at = Math.Max(at, range.LastColumn + 1);
                }
                Room(until);
            }

            void Room(int until)
            {
                if (at < until)
                    line.Kids.Add(new TagNode("TD") { ColumnSpan = until - at });
                at = Math.Max(at, until);
            }
        }
        return table;
    }
}
