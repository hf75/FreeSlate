using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The formats of a pivot table's parts (formats): laid over its cells whenever the table is laid out, and written where
/// cells of the table are formatted. Measured with tests/corpus/xlsx/questions/make, p1 and p2.
/// </summary>
static partial class PivotFormats
{
    /// <summary>
    /// Lays a table's formats over the cells it was just laid out in. They follow each other in their order, the later one
    /// taking the place of what it names itself; a table that does not keep its formats loses them for good.
    /// </summary>
    public static void Lay(PivotTable table)
    {
        var main = table.Main;
        if (table.Root.Element(main + "formats") is not { } formats)
            return;
        if (!table.Definition.PreserveFormatting)
        {
            formats.Remove();
            table.Write();
            return;
        }
        // A format of a field that was taken off the table goes, and does not come back with the field (measured).
        var gone = formats.Elements(main + "format").Where(f => f.Element(main + "pivotArea") is { } area && !On(table.Definition, PivotArea.Read(area))).ToList();
        if (gone.Count > 0)
        {
            gone.Remove();
            Counted(table, formats);
            table.Write();
            if (formats.Parent == null)
                return;
        }
        var (sheet, styles, taken) = (table.Sheet, table.Workbook.Styles, table.TableRange);
        var report = new PivotReport(table);
        var looks = new int[taken.Rows, taken.Columns];
        for (var r = 0; r < taken.Rows; r++)
        {
            for (var c = 0; c < taken.Columns; c++)
                looks[r, c] = sheet.PivotCellStyle(taken.Row + r, taken.Column + c);
        }
        var before = (int[,])looks.Clone();
        var made = new Dictionary<(int Style, BorderSides Edges), int>();
        var block = new HashSet<long>();
        var elements = formats.Elements(main + "format").ToList();
        for (var i = 0; i < elements.Count; i++)
        {
            var element = elements[i];
            if (element.Element(main + "pivotArea") is not { } area)
                continue;
            if ((string?)element.Attribute("action") == "blank")
            {
                // Cells made plain again, whatever the formats before it say.
                foreach (var range in report.Cells(PivotArea.Read(area)))
                {
                    if (range.Intersect(taken) is not { } part)
                        continue;
                    for (var row = part.Row; row <= part.LastRow; row++)
                    {
                        for (var column = part.Column; column <= part.LastColumn; column++)
                            looks[row - taken.Row, column - taken.Column] = before[row - taken.Row, column - taken.Column];
                    }
                }
                continue;
            }
            if (PivotMarkup.Int(element, "dxfId") is not { } id || (uint)id >= (uint)styles.DifferentialFormats.Count)
                continue;
            var format = styles.DifferentialFormats[id];
            made.Clear();
            var described = PivotArea.Read(area);
            var cells = report.Cells(described);
            // The values of an item with its total are written as two formats (PivotArea.Told): lines go around both of them
            // at once, but around the item's label and that of its total by themselves (measured: make p2, "an item of a
            // tabular report: around").
            if (format.Border != null && !format.EachCell)
            {
                while (i + 1 < elements.Count && PivotMarkup.Int(elements[i + 1], "dxfId") == id && elements[i + 1].Element(main + "pivotArea") is { } next
                    && PivotArea.Read(next) is var beside && beside.IsBeside(described))
                {
                    cells = [.. cells, .. report.Cells(beside)];
                    i++;
                }
            }
            var ranges = cells.Select(r => r.Intersect(taken)).OfType<RangeRef>().ToList();
            // Lines around a part go around each block of its cells: labels below each other are one block, not each label
            // (measured: make p2, "the report: around", "an item of a tabular report: around").
            var around = format.Border != null && !format.EachCell && ranges.Count > 1;
            block.Clear();
            if (around)
            {
                foreach (var range in ranges)
                {
                    for (var row = range.Row; row <= range.LastRow; row++)
                    {
                        for (var column = range.Column; column <= range.LastColumn; column++)
                            block.Add(Grid.Key(row, column));
                    }
                }
            }
            foreach (var part in ranges)
            {
                for (var row = part.Row; row <= part.LastRow; row++)
                {
                    for (var column = part.Column; column <= part.LastColumn; column++)
                    {
                        var edges = format.Border == null ? BorderSides.None : format.EachCell ? BorderSides.Outline : around ? Edges(block, row, column) : Edges(part, row, column);
                        ref var look = ref looks[row - taken.Row, column - taken.Column];
                        if (!made.TryGetValue((look, edges), out var over))
                            made[(look, edges)] = over = styles.EnsureOver(look, format, edges);
                        look = over;
                    }
                }
            }
        }
        for (var r = 0; r < taken.Rows; r++)
        {
            for (var c = 0; c < taken.Columns; c++)
            {
                if (looks[r, c] != before[r, c])
                    sheet.SetPivotCellStyle(taken.Row + r, taken.Column + c, looks[r, c]);
            }
        }
    }

    /// <summary>Whether all fields a part of a table names stand on its axes or among its filters.</summary>
    internal static bool On(PivotDefinition definition, PivotArea area) =>
        area.References.All(r => r.Field == -2 || definition.RowFields.Contains(r.Field) || definition.ColumnFields.Contains(r.Field) || definition.PageFields.Exists(p => p.Field == r.Field));

    /// <summary>Writes how many formats the list of them has; an empty list goes.</summary>
    static void Counted(PivotTable table, XElement formats)
    {
        var count = formats.Elements(table.Main + "format").Count();
        if (count == 0)
            formats.Remove();
        else
            formats.SetAttributeValue("count", count);
    }

    /// <summary>The edges of a range a cell stands at.</summary>
    static BorderSides Edges(RangeRef range, int row, int column) =>
        (column == range.Column ? BorderSides.Left : 0) | (row == range.Row ? BorderSides.Top : 0) | (column == range.LastColumn ? BorderSides.Right : 0) | (row == range.LastRow ? BorderSides.Bottom : 0);

    /// <summary>The sides of a cell on which no other cell of the same part lies.</summary>
    static BorderSides Edges(HashSet<long> part, int row, int column)
    {
        var edges = BorderSides.None;
        if (column == 0 || !part.Contains(Grid.Key(row, column - 1)))
            edges |= BorderSides.Left;
        if (row == 0 || !part.Contains(Grid.Key(row - 1, column)))
            edges |= BorderSides.Top;
        if (!part.Contains(Grid.Key(row, column + 1)))
            edges |= BorderSides.Right;
        if (!part.Contains(Grid.Key(row + 1, column)))
            edges |= BorderSides.Bottom;
        return edges;
    }
}
