using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// Formats given to cells of a pivot table, written as formats of the parts the cells are.
static partial class PivotFormats
{
    /// <summary>
    /// Notes a change of the format of cells: each pivot table that has some of them gets it for the parts these cells are,
    /// so that the parts have it wherever the table shows them next. A table that does not keep its formats notes nothing.
    /// </summary>
    /// <param name="lines">Lines around and between the cells, in place of the change's border.</param>
    /// <param name="whole">Whether the change is all that a style names.</param>
    public static void Given(Worksheet sheet, RangeRef range, FormatChange change, XElement? lines = null, bool whole = false)
    {
        foreach (var table in Touched(sheet, range))
            Add(table, new PivotReport(table).Areas(range), Aligned(table, [range], change), lines, whole);
    }

    /// <summary>
    /// The lines of cells as a table remembers them: around each block of a part and between its rows. Lines between
    /// columns Excel forgets with the next layout, unless all cells got lines on all sides at once (measured: make p2,
    /// "values: lines everywhere", and p3, "lines all over at once"); null where nothing is left.
    /// </summary>
    public static XElement? Lines(BorderSides sides, BorderEdge line)
    {
        if ((sides & BorderSides.All) != BorderSides.All)
            sides &= ~BorderSides.InsideVertical;
        return sides == BorderSides.None ? null : Stylesheet.Lines(sides, line);
    }

    /// <summary>
    /// A change with all it does to cells: an indent also aligns those on the left that have no alignment yet; where all
    /// have one it is noted alone (measured: make p1, "a label of compact form indented").
    /// </summary>
    public static FormatChange Aligned(PivotTable table, IEnumerable<RangeRef> ranges, FormatChange change)
    {
        if (change is not { Indent: > 0, Horizontal: null })
            return change;
        var (sheet, styles, filled) = (table.Sheet, table.Workbook.Styles, table.TableRange);
        foreach (var range in ranges)
        {
            if (range.Intersect(filled) is not { } part)
                continue;
            for (var row = part.Row; row <= part.LastRow; row++)
            {
                for (var column = part.Column; column <= part.LastColumn; column++)
                {
                    if (styles.CellFormat(sheet.PivotCellStyle(row, column)).Alignment.Horizontal == HorizontalAlignment.General)
                        return change with { Horizontal = HorizontalAlignment.Left };
                }
            }
        }
        return change;
    }

    /// <summary>The cells of a range that belong to pivot tables which keep their formats.</summary>
    public static List<RangeRef> Kept(Worksheet sheet, RangeRef range) => [.. Touched(sheet, range).SelectMany(t => t.Filled).Select(f => f.Intersect(range)).OfType<RangeRef>()];

    /// <summary>
    /// Takes from the pivot tables that have some of the cells all of their formats: clearing one cell of its formats has
    /// Excel forget those of the whole table, whatever parts they are of (measured: p3, "cleared of two formats one").
    /// </summary>
    public static void Cleared(Worksheet sheet, RangeRef range)
    {
        foreach (var table in Touched(sheet, range))
        {
            if (table.Root.Element(table.Main + "formats") is not { } formats)
                continue;
            formats.Remove();
            table.Write();
        }
    }

    /// <summary>The pivot tables of a sheet that have cells of a range and keep their formats.</summary>
    static List<PivotTable> Touched(Worksheet sheet, RangeRef range)
    {
        var tables = new List<PivotTable>();
        foreach (var table in sheet.PivotTables)
        {
            try
            {
                if (table.TableRange.Intersect(range) != null && table.Definition.PreserveFormatting)
                    tables.Add(table);
            }
            catch (InvalidDataException)
            {
                // A definition nobody can read keeps nothing.
            }
        }
        return tables;
    }

    /// <summary>
    /// Notes a change of the format of parts of a table. What some of a label's cells get is the whole label's, but for a
    /// fill and lines, which stay with the cells (measured: p3, "part of a label"); a number format for all values of a data
    /// field is the data field's own from then on, too.
    /// </summary>
    public static void Add(PivotTable table, IReadOnlyList<PivotArea> parts, FormatChange change, XElement? lines = null, bool whole = false)
    {
        var rest = change with { Fill = null, Border = null };
        if (parts.Any(p => p.Offset != null) && rest.Parts != FormatParts.None)
        {
            Put(table, [.. parts.Select(p => p.Offset == null ? p : p.OfAll()).DistinctBy(p => p.ToString())], rest, null, whole);
            change = new FormatChange { Fill = change.Fill, Border = change.Border };
        }
        Put(table, parts, change, lines, whole);
        if (rest.NumberFormat is { } code)
            Number(table, parts, code);
    }

    /// <summary>
    /// Adds a format for each part, behind those the table has. Of these the ones go that say nothing any more: a part in
    /// one of the new ones whose format names nothing but what the new one names, too (measured: a value made bold and then
    /// its row not leaves the row's format alone; a value filled and then its row made bold leaves both).
    /// </summary>
    static void Put(PivotTable table, IReadOnlyList<PivotArea> parts, FormatChange change, XElement? lines, bool whole)
    {
        if (parts.Count == 0 || change.Parts == FormatParts.None && lines == null)
            return;
        var (main, styles) = (table.Main, table.Workbook.Styles);
        var formats = PivotMarkup.Child(table.Root, "formats", PivotMarkup.TableOrder);
        var before = formats.Elements(main + "format").Select(f => (Element: f, Area: f.Element(main + "pivotArea") is { } area ? PivotArea.Read(area) : null,
            Format: PivotMarkup.Int(f, "dxfId") is { } own && (uint)own < (uint)styles.DifferentialFormats.Count ? styles.DifferentialFormats[own] : null)).Where(f => f.Area != null && f.Format != null).ToList();
        // A fill of cells that have one already names its color alone.
        var filled = false;
        if (change.Fill is { Pattern: FillPattern.Solid } && !whole && before.Exists(f => f.Format!.Fill != null))
        {
            var report = new PivotReport(table);
            var cells = parts.SelectMany(report.Cells).ToList();
            filled = before.Exists(f => f.Format!.Fill != null && report.Cells(f.Area!).Exists(r => cells.Exists(c => c.Intersects(r))));
        }
        var given = new List<(PivotArea Part, List<PivotArea> Told, int Id)>();
        foreach (var part in parts)
        {
            var told = part.Told().ToList();
            var drawn = lines;
            // The lines a part got one side after the other are one border of it (measured: make p2, "a value: around").
            if (lines != null && lines.Attribute("outline") == null && told.Select(t => t.ToString()).ToHashSet() is var names
                && before.FindLast(f => names.Contains(f.Area!.ToString())).Format is { Border: not null, EachCell: false } earlier && Stylesheet.NamesLinesOnly(earlier))
                drawn = Stylesheet.Joined(lines, earlier);
            given.Add((part, told, styles.AddDifferentialFormat(change, drawn, pattern: !filled, whole)));
        }
        foreach (var (old, area, format) in before)
        {
            if (given.Exists(g => Stylesheet.NamesAll(styles.DifferentialFormats[g.Id], format!) && (area!.Within(g.Part) || g.Told.Exists(area.Within))))
                old.Remove();
        }
        foreach (var (_, told, id) in given)
        {
            foreach (var part in told)
                formats.Add(new XElement(main + "format", new XAttribute("dxfId", id), part.Write(main)));
        }
        Counted(table, formats);
        table.Write();
    }

    /// <summary>Makes a number format given to all values of a data field the data field's own (measured: p3; the parts of one item, or of several data fields, leave them theirs).</summary>
    static void Number(PivotTable table, IReadOnlyList<PivotArea> parts, string code)
    {
        var fields = table.Definition.DataFields;
        var changed = false;
        foreach (var part in parts)
        {
            if (part.Type is not (PivotArea.Kind.Normal or PivotArea.Kind.All) || part.LabelOnly || part.GrandRow || part.GrandColumn)
                continue;
            var data = part.References switch { [] when fields.Count == 1 => 0, [{ Field: -2, Items: [var only] }] => only, _ => -1 };
            if ((uint)data >= (uint)fields.Count)
                continue;
            var id = table.Workbook.Styles.EnsureNumberFormat(Formats.NumberFormat.Taken(code));
            fields[data].Element!.SetAttributeValue("numFmtId", id == 0 ? null : PivotMarkup.Text(id));
            changed = true;
        }
        if (changed)
            table.Write();
    }

    /// <summary>
    /// The number format of a data field changed: where cells of the table have number formats of their own the new one is
    /// laid over them (measured: p1, "the data field formatted after the cell"); part of a change of the table.
    /// </summary>
    public static void Numbered(PivotTable table, int data, string? code)
    {
        var styles = table.Workbook.Styles;
        if (!Read(table).Exists(f => f.Change.NumberFormat != null && !f.Area.LabelOnly))
            return;
        var area = new PivotArea { Outline = false, FieldPosition = 0, References = [new PivotArea.Reference { Field = -2, Items = [data] }] };
        var formats = PivotMarkup.Child(table.Root, "formats", PivotMarkup.TableOrder);
        formats.Add(new XElement(table.Main + "format", new XAttribute("dxfId", styles.AddDifferentialFormat(new FormatChange { NumberFormat = code ?? "General" }, null, pattern: true, whole: false)), area.Write(table.Main)));
        Counted(table, formats);
    }

    /// <summary>The formats a table has for its parts, in the order they are laid over each other.</summary>
    public static List<PivotFormat> Read(PivotTable table)
    {
        var (main, styles, list) = (table.Main, table.Workbook.Styles, new List<PivotFormat>());
        foreach (var format in table.Root.Element(main + "formats")?.Elements(main + "format") ?? [])
        {
            if (format.Element(main + "pivotArea") is { } area && PivotMarkup.Int(format, "dxfId") is { } id && (uint)id < (uint)styles.DifferentialFormats.Count)
                list.Add(new PivotFormat(PivotArea.Read(area), Stylesheet.ChangeOver(styles.DifferentialFormats[id], styles)));
        }
        return list;
    }
}
