using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// Makes the records of a log (ECMA-376 Part 1, 18.11.1) as Excel writes them (measured). The numbers of the sheets are those the
/// workbook's part gives them (sheetId).
/// </summary>
sealed class ChangeRecords(Workbook book, XNamespace main, Func<Worksheet, int> number)
{
    /// <summary>The namespace of the records.</summary>
    public XNamespace Main => main;

    /// <summary>The number of a sheet in the logs.</summary>
    public Func<Worksheet, int> Number => number;

    /// <summary>What the records begin with: their number, and whether they take another change back.</summary>
    XElement Record(string name, int id, bool undoes) => new(main + name, new XAttribute("rId", id), undoes ? new XAttribute("ua", "1") : null);

    /// <summary>
    /// A cell got another content: &lt;rcc rId="1" sId="1"&gt;&lt;oc r="A1"&gt;…&lt;/oc&gt;&lt;nc r="A1"&gt;…&lt;/nc&gt;&lt;/rcc&gt;. A cell that held nothing
    /// before has no old content; one that takes a change back does not say what it takes away.
    /// </summary>
    /// <param name="shown">The number format of the cell, under which the list shows the content; null where the log does not say it, as for a change that takes another one back.</param>
    /// <param name="oldFormat">The format of the cell before, and what it is after: as elements that hold a differential format, where it is another one.</param>
    public XElement Cell(int id, Worksheet sheet, CellRef at, LoggedCell? before, LoggedCell? after, Formats.NumberFormat? shown, bool undoes, XElement? oldFormat = null, XElement? newFormat = null)
    {
        var record = Record("rcc", id, undoes);
        var (old, now) = (oldFormat is { HasElements: true }, newFormat is { HasElements: true });
        record.Add(new XAttribute("sId", number(sheet)), old ? new XAttribute("odxf", "1") : null, now ? new XAttribute("dxf", "1") : null, Shown(after, shown),
            before is { IsEmpty: false } ? (before with { Cell = at }).Element(main + "oc") : null,
            after is { IsEmpty: false } ? (after with { Cell = at }).Element(main + "nc") : new XElement(main + "nc", new XAttribute("r", at.ToString())),
            old ? new XElement(main + "odxf", oldFormat!.Elements()) : null, now ? new XElement(main + "ndxf", newFormat!.Elements()) : null);
        return record;
    }

    /// <summary>How the list shows the number a cell holds.</summary>
    static XAttribute? Shown(LoggedCell? cell, Formats.NumberFormat? format) =>
        cell is { Formula: null, Value.Kind: ValueKind.Number } && format != null && LoggedFormat.Shown(format) is > 0 and var id ? new XAttribute("numFmtId", id) : null;

    /// <summary>What stands behind a change that takes another one back: the number of that one.</summary>
    public XElement Undone(int id, Worksheet? sheet) => new(main + "rcft", new XAttribute("rId", id), new XAttribute("ua", "1"), sheet == null ? null : new XAttribute("sheetId", number(sheet)));

    /// <summary>
    /// Rows or columns were put in, or one was taken out: &lt;rrc rId="2" sId="1" ref="A3:XFD5" action="insertRow"/&gt;. Excel writes
    /// one record for all lines put in together, and one for each that is taken out.
    /// </summary>
    public XElement Lines(int id, LineEdit edit, bool undoes)
    {
        var record = Record("rrc", id, undoes);
        record.Add(new XAttribute("sId", number(edit.Sheet)), new XAttribute("ref", Reference(edit)), new XAttribute("action", (edit.Insert ? "insert" : "delete") + (edit.Rows ? "Row" : "Col")));
        return record;
    }

    static string Reference(LineEdit edit)
    {
        var (first, last) = edit.Rows ? (new CellRef(edit.At, 0), new CellRef(edit.Last, Grid.Columns - 1)) : (new CellRef(0, edit.At), new CellRef(Grid.Rows - 1, edit.Last));
        return first + ":" + last;
    }

    /// <summary>What a cell held that was lost with a change, for the record of that one.</summary>
    public XElement Held(Worksheet sheet, LoggedCell cell) => new(main + "rcc", new XAttribute("rId", "0"), new XAttribute("sId", number(sheet)), cell.Element(main + "nc"));

    /// <summary>What a line that is taken out takes along, for the record of it: the references it takes cells from, its format, its cells with their contents and formats.</summary>
    public IEnumerable<XElement> Taken(LineEdit edit)
    {
        foreach (var lost in LostReference.Of(book, edit))
            yield return lost.Element(main, number);
        foreach (var element in Line(edit, false))
            yield return element;
    }

    /// <summary>The format of a line and its cells with their contents and formats.</summary>
    /// <param name="back">Whether the line comes back: then its format is written even where it says nothing.</param>
    public IEnumerable<XElement> Line(LineEdit edit, bool back)
    {
        var style = edit.Rows ? edit.Sheet.Cells.Row(edit.At) is { } row && (row.Flags & RowFlags.CustomFormat) != 0 ? row.Style : 0 : edit.Sheet.ColumnStyle(edit.At);
        var look = LoggedFormat.Of(book.Styles, style);
        yield return new XElement(main + "rfmt", new XAttribute("sheetId", number(edit.Sheet)), new XAttribute("xfDxf", "1"), new XAttribute("sqref", Reference(edit)), new XAttribute("start", "0"), new XAttribute("length", "0"),
            look.Length > 0 ? LoggedFormat.Element(look, main + "dxf") : back ? new XElement(main + "dxf") : null);
        foreach (var cell in Contents(edit.Sheet, edit.Rows ? new RangeRef(edit.At, 0, edit.Last, Grid.Columns - 1) : new RangeRef(0, edit.At, Grid.Rows - 1, edit.Last), style))
            yield return cell;
    }

    /// <summary>The most ranges one record of a format names.</summary>
    public const int MostAreas = 64;

    /// <summary>
    /// A format was given to cells: &lt;rfmt sheetId="1" sqref="A1:B3" start="0" length="2147483647"&gt;&lt;dxf&gt;…, without a number. Start and length say
    /// how much of their texts it is about: all of it for the letters, nothing for the letters' color, fills and lines; they are not
    /// there for all else (measured).
    /// </summary>
    /// <param name="look">The content of the differential format.</param>
    public XElement Format(Worksheet sheet, IEnumerable<RangeRef> areas, string look)
    {
        var format = LoggedFormat.Element(look, main + "dxf");
        int? length = format.Element(main + "font")?.Elements().Any(e => e.Name.LocalName != "color") == true ? int.MaxValue
            : format.Elements().Any(e => e.Name.LocalName is "font" or "fill" or "border") ? 0 : null;
        return new XElement(main + "rfmt", new XAttribute("sheetId", number(sheet)), new XAttribute("sqref", string.Join(' ', areas.Select(a => a.IsSingleCell ? a.First.ToString() : a.First + ":" + a.Last))),
            length is { } all ? new[] { new XAttribute("start", "0"), new XAttribute("length", all) } : null, format);
    }

    /// <summary>The cells of a range that hold something, as records without a number, and the formats of those that have nothing else.</summary>
    /// <param name="line">The format of the line they are in: only what a cell has otherwise is told (measured).</param>
    public IEnumerable<XElement> Contents(Worksheet sheet, RangeRef range, int line = 0)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                var (column, style) = (row.Cells[i].Column, row.Cells[i].Style);
                var held = LoggedCell.Of(sheet, r, column);
                var look = LoggedFormat.Of(book.Styles, style, line);
                if (held != null)
                {
                    yield return new XElement(main + "rcc", new XAttribute("rId", "0"), new XAttribute("sId", number(sheet)), look.Length > 0 ? new XAttribute("dxf", "1") : null, Shown(held, book.Styles.CellFormat(style).NumberFormat(Culture.EnUS)),
                        held.Element(main + "nc"), look.Length > 0 ? LoggedFormat.Element(look, main + "ndxf") : null);
                }
                else if (look.Length > 0)
                {
                    yield return new XElement(main + "rfmt", new XAttribute("sheetId", number(sheet)), new XAttribute("sqref", new CellRef(r, column).ToString()), new XAttribute("start", "0"), new XAttribute("length", "0"),
                        LoggedFormat.Element(look, main + "dxf"));
                }
            }
        }
    }

    /// <summary>
    /// Cells were cut and put in elsewhere: &lt;rm rId="3" sheetId="1" source="B18" destination="B16" sourceSheetId="1"&gt;, with what they were
    /// put onto, and the references that named it.
    /// </summary>
    public XElement Move(int id, BlockMove move, bool undoes)
    {
        var record = Record("rm", id, undoes);
        record.Add(new XAttribute("sheetId", number(move.Target)), new XAttribute("source", move.Block.ToString()), new XAttribute("destination", move.Destination.ToString()),
            new XAttribute("sourceSheetId", number(move.Sheet)));
        return record;
    }

    /// <summary>What cells that are moved are put onto, for the record of the move; without the moved cells themselves, where the two overlap.</summary>
    public IEnumerable<XElement> Covered(BlockMove move)
    {
        foreach (var lost in LostReference.Of(book, move))
            yield return lost.Element(main, number);
        foreach (var cell in Contents(move.Target, move.Destination))
        {
            if (!move.OnItsSheet || !CellRef.TryParse((string?)(cell.Element(main + "nc")?.Attribute("r") ?? cell.Attribute("sqref")), out var at) || !move.Block.Contains(at))
                yield return cell;
        }
    }

    /// <summary>A sheet was added: &lt;ris rId="4" sheetId="3" name="[Book1.xlsx]Third" sheetPosition="2"/&gt;.</summary>
    public XElement Added(int id, Worksheet sheet, string name, int position)
    {
        var record = Record("ris", id, false);
        record.Add(new XAttribute("sheetId", number(sheet)), new XAttribute("name", InFile(name)), new XAttribute("sheetPosition", position));
        return record;
    }

    /// <summary>A sheet was renamed: &lt;rsnm rId="5" sheetId="2" oldName="[Book1.xlsx]More" newName="[Book1.xlsx]Others"/&gt;.</summary>
    public XElement Renamed(int id, Worksheet sheet, string before, string after, bool undoes)
    {
        var record = Record("rsnm", id, undoes);
        record.Add(new XAttribute("sheetId", number(sheet)), new XAttribute("oldName", InFile(before)), new XAttribute("newName", InFile(after)));
        return record;
    }

    /// <summary>A sheet's name behind the file's.</summary>
    string InFile(string sheet) => Strings.XString.Encode($"[{book.BookName(book.Culture) ?? "Book.xlsx"}]{sheet}");

    /// <summary>A defined name was made, changed or taken away: &lt;rdn rId="6" name="Total"&gt;&lt;formula&gt;…&lt;/formula&gt;&lt;oldFormula&gt;…&lt;/oldFormula&gt;&lt;/rdn&gt;.</summary>
    public XElement Name(int id, string name, Worksheet? owner, string? before, string? after, bool wasHidden, bool hidden, bool undoes)
    {
        var record = Record("rdn", id, undoes);
        record.Add(owner == null ? null : new XAttribute("localSheetId", number(owner)), new XAttribute("name", Strings.XString.Encode(name)), hidden ? new XAttribute("hidden", "1") : null,
            wasHidden ? new XAttribute("oldHidden", "1") : null, after == null ? null : new XElement(main + "formula", Strings.XString.Encode(after)), before == null ? null : new XElement(main + "oldFormula", Strings.XString.Encode(before)));
        return record;
    }
}
