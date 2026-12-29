using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The labels formulas of a spreadsheet may name cells by: 'Sales' is the column below the cell that says so, or the row beside it. A workbook has no such names: a formula
/// gets the cells a label stands for, which come to the one in the formula's row or column where one value is asked for, as the label does. First come the ranges of labels
/// the file tells, then, unless it says no, the labels of the formula's own table. The rules are measured with LibreOffice.
/// </summary>
sealed class OdsLabels(List<OdsSheet> sheets)
{
    /// <summary>Cells with labels, and the cells they stand for: each label for its column, or each for its row.</summary>
    sealed record Told(string Sheet, RangeRef Names, string DataSheet, RangeRef Data, bool Columns);

    readonly List<Told> told = [];

    /// <summary>
    /// The cells of a table that hold something, and whether that is a number; where each text stands; and, for those asked for, how far cells that hold something go on
    /// from there, down or across.
    /// </summary>
    sealed class Holdings
    {
        public readonly Dictionary<(int Row, int Column), bool> Cells = [];
        public readonly Dictionary<string, List<(int Row, int Column)>> Places = new(StringComparer.CurrentCultureIgnoreCase);
        readonly Dictionary<(int Row, int Column, bool Down), int> runs = [];

        public int Last(int row, int column, bool down)
        {
            if (runs.TryGetValue((row, column, down), out var last))
                return last;
            last = down ? row : column;
            while (Cells.ContainsKey(down ? (last + 1, column) : (row, last + 1)))
                last++;
            return runs[(row, column, down)] = last;
        }
    }

    /// <summary>Made when a label is asked for.</summary>
    readonly Dictionary<OdsSheet, Holdings> held = [];

    /// <summary>The most cells of a table labels are looked for in, and the most that say the same.</summary>
    const int MostCells = 1_000_000, MostAlike = 1000;

    /// <summary>Whether labels are looked for beyond those the file tells.</summary>
    public bool Finds { get; set; } = true;

    public void Take(XElement ranges)
    {
        string? Said(XElement range, string name) => (string?)range.Attribute(OdsNs.XTable + name);
        foreach (var range in ranges.Elements(OdsNs.XTable + "label-range"))
        {
            if (OdsReader.Addresses(Said(range, "label-cell-range-address")) is [var names] && OdsReader.Addresses(Said(range, "data-cell-range-address")) is [var data])
                told.Add(new Told(names.Sheet, names.Range, data.Sheet, data.Range, Said(range, "orientation") != "row"));
        }
    }

    Holdings Held(OdsSheet sheet)
    {
        if (held.TryGetValue(sheet, out var all))
            return all;
        held[sheet] = all = new Holdings();
        foreach (var row in sheet.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (!cell.HasContent || cell.Covered)
                    continue;
                var number = cell.ExtType != "error" && cell.ValueType is "float" or "percentage" or "currency" or "date" or "time" or "boolean";
                List<(int Row, int Column)>? places = null;
                if (!number && (cell.StringValue ?? OdsReader.Text(cell)) is { Length: > 0 } text && !all.Places.TryGetValue(text, out places))
                    all.Places[text] = places = [];
                // Many alike are no labels.
                for (var r = row.First; r < row.First + Math.Min(row.Count, MostAlike) && all.Cells.Count < MostCells; r++)
                {
                    for (var c = cell.First; c < cell.First + Math.Min(cell.Count, MostAlike); c++)
                    {
                        all.Cells[(r, c)] = number;
                        if (places?.Count < MostAlike)
                            places.Add((r, c));
                    }
                }
            }
        }
        return all;
    }

    /// <summary>The cells a label stands for in a formula, as the formulas of a workbook name them; null where nothing is called so.</summary>
    public string? Find(string label, OdsSheet from, int row, int column, IReadOnlyDictionary<string, string> renamed)
    {
        foreach (var range in told.OrderByDescending(t => t.Columns))
        {
            if (sheets.Find(s => s.Source == range.Sheet) is not { } sheet)
                continue;
            foreach (var (r, c) in Held(sheet).Places.GetValueOrDefault(label) ?? [])
            {
                if (r < range.Names.Row || r > range.Names.LastRow || c < range.Names.Column || c > range.Names.LastColumn)
                    continue;
                var data = range.Data;
                var line = range.Columns ? data.Column + c - range.Names.Column : data.Row + r - range.Names.Row;
                if (line > (range.Columns ? data.LastColumn : data.LastRow))
                    continue;
                var own = range.DataSheet == from.Source ? "" : Culture.EnUS.SheetName(renamed.GetValueOrDefault(range.DataSheet) ?? range.DataSheet) + "!";
                return own + Markup(range.Columns ? data with { Column = line, LastColumn = line } : data with { Row = line, LastRow = line });
            }
        }
        return Finds && Nearest(Held(from), label, row, column) is var (r1, c1) && Beside(Held(from), r1, c1, row, column) is { } found ? Markup(found) : null;
    }

    /// <summary>
    /// The label that is meant where several cells say it: the nearest of those above the formula and to its left, else the nearest of those to its left, else the first,
    /// column by column.
    /// </summary>
    static (int Row, int Column)? Nearest(Holdings held, string label, int row, int column)
    {
        ((int Row, int Column) At, (int, long, long) Rank)? best = null;
        foreach (var at in held.Places.GetValueOrDefault(label) ?? [])
        {
            if (at == (row, column))
                continue;
            var (down, across) = ((long)row - at.Row, (long)column - at.Column);
            (int, long, long) rank = across < 0 ? (2, at.Column, at.Row) : (down < 0 ? 1 : 0, down * down + across * across, at.Column);
            if (best is not { } found || rank.CompareTo(found.Rank) < 0)
                best = (at, rank);
        }
        return best?.At;
    }

    /// <summary>
    /// The cells below a label, or beside it where no number is below it but one beside it: from the next cell, or the one after where that is empty, to the first empty one
    /// or the formula itself.
    /// </summary>
    static RangeRef? Beside(Holdings held, int r, int c, int row, int column)
    {
        var below = held.Cells.GetValueOrDefault((r + 1, c)) || !held.Cells.GetValueOrDefault((r, c + 1));
        bool Holds(int n) => (below ? (r + n, c) : (r, c + n)) is var at && at != (row, column) && held.Cells.ContainsKey(at);
        var first = Holds(1) ? 1 : 2;
        if (!Holds(first))
            return null;
        if (!below)
            return new RangeRef(r, c + first, r, held.Last(r, c + first, false) is var right && row == r && column > c + first && column <= right ? column - 1 : right);
        return new RangeRef(r + first, c, held.Last(r + first, c, true) is var bottom && column == c && row > r + first && row <= bottom ? row - 1 : bottom, c);
    }

    /// <summary>A range with places that stay where the formula is copied to: a label does not go along.</summary>
    static string Markup(RangeRef range)
    {
        static string Corner(int row, int column) => "$" + CellRef.ColumnName(column) + "$" + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        return range.IsSingleCell ? Corner(range.Row, range.Column) : Corner(range.Row, range.Column) + ":" + Corner(range.LastRow, range.LastColumn);
    }
}
