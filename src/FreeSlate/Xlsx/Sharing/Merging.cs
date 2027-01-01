using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// Makes the changes of a copy of a shared workbook in the workbook itself, as Excel does when it merges the two (measured): behind the workbook's own,
/// so that what both changed is as the copy has it, and where the rows, columns and cells are now that were moved here since the two parted.
/// </summary>
/// <param name="book">The workbook that gets them.</param>
/// <param name="sheets">The numbers of its sheets, which are the same in the copy.</param>
sealed class Merging(Workbook book, Dictionary<int, Worksheet> sheets)
{
    /// <summary>What moved cells here since the two parted, as it would be if what the copy did so far had been there before it.</summary>
    List<CellEdit> own = [];

    /// <summary>The formats the workbook gave its cells since the two parted, by where these are now.</summary>
    readonly List<(Worksheet Sheet, RangeRef Area, XElement Format)> looks = [];

    /// <summary>Takes in a change the workbook has and the copy has not.</summary>
    public void Known(ChangeLog.Record record)
    {
        if (Moving(record) is { } edit)
        {
            own.Add(edit);
            Follow(edit);
        }
        else if (record.Name == "rfmt" && sheets.TryGetValue(record.SheetId, out var sheet) && RangeRef.TryParseList((string?)record.Element.Attribute("sqref") ?? "", out var areas)
            && record.Element.Element(record.Element.Name.Namespace + "dxf") is { } look)
            looks.AddRange(areas.Select(area => (sheet, area, look)));
    }

    /// <summary>Has the workbook's own formats go along with their cells.</summary>
    void Follow(CellEdit edit)
    {
        for (var i = looks.Count - 1; i >= 0; i--)
        {
            var (sheet, area, look) = looks[i];
            if (edit.Map(ref sheet, ref area, false) == Fate.Lost)
                looks.RemoveAt(i);
            else
                looks[i] = (sheet, area, look);
        }
    }

    /// <summary>
    /// Gives the cells the formats again that the workbook gave them itself: of two formats of one cell its own counts, and not the
    /// copy's as it is with contents (measured with sizes, alignments and lines).
    /// </summary>
    public void Settle()
    {
        foreach (var (sheet, area, look) in looks)
            LoggedFormat.Lay(sheet, area, look);
    }

    /// <summary>The edit of a record that moves cells, of a sheet the workbook had when the two parted.</summary>
    CellEdit? Moving(ChangeLog.Record record)
    {
        var element = record.Element;
        if (!sheets.TryGetValue(record.SheetId, out var sheet))
            return null;
        if (record.Name == "rrc" && RangeRef.TryParse((string?)element.Attribute("ref"), out var lines) && (string?)element.Attribute("action") is { } action)
            return ChangeHistory.Lines(sheet, action.EndsWith("Row", StringComparison.Ordinal), action.StartsWith("insert", StringComparison.Ordinal), lines);
        return record.Name == "rm" && RangeRef.TryParse((string?)element.Attribute("source"), out var source) && CellRef.TryParse(((string?)element.Attribute("destination"))?.Split(':')[0], out var to)
            && to.Row + source.Rows <= Grid.Rows && to.Column + source.Columns <= Grid.Columns
            ? new BlockMove(sheets.GetValueOrDefault(ChangeLog.Number(element, "sourceSheetId"), sheet), source, sheet, to) : null;
    }

    /// <summary>Makes a change of the copy here; false for one that finds nothing here it could change.</summary>
    public bool Take(ChangeHistory.Entry entry)
    {
        var element = entry.Record.Element;
        var main = element.Name.Namespace;
        if (entry.Kind == TrackedChangeKind.SheetAdded)
        {
            // Its place is that among the sheets the copy had then.
            var place = ChangeLog.Number(element, "sheetPosition");
            var added = place < book.Sheets.Count ? book.AddSheet(Free(entry.Name), before: book.Sheets[place]) : book.AddSheet(Free(entry.Name), after: book.Sheets[^1]);
            sheets[ChangeLog.Number(element, "sheetId")] = added;
            // What the workbook itself did on a sheet of the same number was on another one.
            own = [.. own.Where(e => e.Sheets.All(s => book.Sheets.Contains(s)))];
            return true;
        }
        if (entry.Kind == TrackedChangeKind.Name)
            return Name(entry, element, main);
        if (!sheets.TryGetValue(entry.Record.SheetId, out var sheet))
            return false;
        switch (entry.Kind)
        {
            case TrackedChangeKind.Cell when LoggedCell.Read(element.Element(main + "nc") ?? element.Element(main + "oc"), book) is { } cell && Here(sheet, cell.Cell) is var (there, at):
                if (element.Element(main + "nc") == null || cell.IsEmpty)
                    there.ClearCells(new RangeRef(at), CellClear.Contents);
                else
                    (cell.Formula is { } formula ? cell with { Formula = Formula(formula, sheet, cell.Cell) } : cell).Put(there, at);
                Restyle(there, new RangeRef(at), element.Element(main + "ndxf"));
                return true;
            case TrackedChangeKind.Format when RangeRef.TryParseList((string?)element.Attribute("sqref") ?? "", out var areas) && element.Element(main + "dxf") is { } format:
                foreach (var area in areas)
                {
                    if (Here(sheet, area) is var (on, range))
                        Restyle(on, range, format);
                }
                return true;
            case TrackedChangeKind.SheetRenamed when book.Sheet(entry.Name) == null:
                book.RenameSheet(sheet, entry.Name);
                return true;
            // The log does not say the words of a note: they are what the copy shows now.
            case TrackedChangeKind.Note when CellRef.TryParse((string?)element.Attribute("cell"), out var noted) && Here(sheet, noted) is var (kept, by):
                if (entry.Spots is [{ Gone: false } spot] && spot.Sheet.Note(spot.Area.Row, spot.Area.Column) is { } note)
                    kept.SetNote(by.Row, by.Column, note.Text, note.Author);
                else
                    kept.RemoveNote(by.Row, by.Column);
                return true;
            default:
                return Moving(entry.Record) is { } edit && Move(edit);
        }
    }

    static void Restyle(Worksheet sheet, RangeRef range, XElement? format)
    {
        if (format is { HasElements: true })
            LoggedFormat.Lay(sheet, range, format);
    }

    /// <summary>A name for a sheet that none has: "Data (2)" where there is a "Data".</summary>
    string Free(string name)
    {
        var free = name;
        for (var i = 2; book.Sheet(free) != null; i++)
            free = $"{name[..Math.Min(name.Length, 26)]} ({i})";
        return free;
    }

    bool Name(ChangeHistory.Entry entry, XElement element, XNamespace main)
    {
        var owner = element.Attribute("localSheetId") == null ? null : sheets.GetValueOrDefault(ChangeLog.Number(element, "localSheetId"));
        if (element.Element(main + "formula")?.Value is not { } text)
            return book.Names.Remove(entry.Name, owner);
        if (FormulaParser.TryParse(Strings.XString.Decode(text), 0, 0) is not { } formula)
            return false;
        foreach (var edit in own)
            formula = new ReferenceRewriter(book, edit).Name(formula) ?? formula;
        book.Names.Put(entry.Name, FormulaWriter.Write(formula, 0, 0), owner).Hidden = ChangeLog.Flag(element, "hidden");
        return true;
    }

    /// <summary>Where a cell of the copy is here; null where it is gone.</summary>
    (Worksheet Sheet, CellRef At)? Here(Worksheet sheet, CellRef at)
    {
        var (row, column) = (at.Row, at.Column);
        foreach (var edit in own)
        {
            if (!edit.Place(ref sheet, ref row, ref column))
                return null;
        }
        return (sheet, new CellRef(row, column));
    }

    (Worksheet Sheet, RangeRef Area)? Here(Worksheet sheet, RangeRef area)
    {
        foreach (var edit in own)
        {
            if (edit.Map(ref sheet, ref area, false) == Fate.Lost)
                return null;
        }
        return (sheet, area);
    }

    /// <summary>A formula of the copy as it reads here.</summary>
    string Formula(string text, Worksheet sheet, CellRef at)
    {
        if (FormulaParser.TryParse(text, at.Row, at.Column) is not { } formula)
            return text;
        var (row, column) = (at.Row, at.Column);
        foreach (var edit in own)
        {
            var (from, r, c) = (sheet, row, column);
            edit.Place(ref sheet, ref row, ref column);
            formula = new ReferenceRewriter(book, edit).Cell(formula, from, r, c, sheet, row, column) ?? formula;
        }
        return FormulaWriter.Write(formula, row, column);
    }

    // ---------------------------------------------------------------- what moves cells

    bool Move(CellEdit edit)
    {
        if (edit is LineEdit { Insert: false, Count: > 1 } several)
        {
            // Lines are taken out one by one, from the last.
            var any = false;
            for (var line = several.Last; line >= several.At; line--)
                any |= Move(One(several, line, 1));
            return any;
        }
        var ahead = new List<CellEdit>();
        CellEdit? here = edit;
        foreach (var step in own)
        {
            if (here == null)
                ahead.Add(step);
            else
            {
                ahead.AddRange(Through(step, here));
                here = Through(here, step).FirstOrDefault();
            }
        }
        own = ahead;
        switch (here)
        {
            case LineEdit lines:
                CellEditor.Apply(lines);
                Follow(lines);
                return true;
            case BlockMove move:
                RangeEditor.Move(move.Sheet, move.Block, move.Target, move.Destination.First);
                Follow(move);
                return true;
            default:
                return false;
        }
    }

    static LineEdit One(LineEdit like, int at, int count) => new(like.Sheet, like.Rows, like.Insert, at, count, like.BandFirst, like.BandLast);

    /// <summary>What an edit is once another one was made before it: none where that did it already, two where it lies on both sides of what the other put in.</summary>
    static IEnumerable<CellEdit> Through(CellEdit edit, CellEdit other)
    {
        if (edit is BlockMove move)
        {
            var (sheet, block, target, destination) = (move.Sheet, move.Block, move.Target, move.Destination);
            if (other.Map(ref sheet, ref block, false) != Fate.Lost && other.Map(ref target, ref destination, false) != Fate.Lost && (block.Rows, block.Columns) == (destination.Rows, destination.Columns))
                yield return new BlockMove(sheet, block, target, destination.First);
            yield break;
        }
        if (edit is not LineEdit lines || other is not LineEdit first || !ReferenceEquals(first.Sheet, lines.Sheet) || first.Rows != lines.Rows)
        {
            yield return edit;
            yield break;
        }
        if (lines.Insert)
        {
            // In lines that are gone, where they were.
            yield return One(lines, first.Line(lines.At) is >= 0 and var at ? at : first.At, lines.Count);
            yield break;
        }
        // From the last to the first, as the places of those before them stay then.
        for (var end = lines.Last; end >= lines.At;)
        {
            var last = first.Line(end);
            var begin = end;
            while (begin > lines.At && last >= 0 && first.Line(begin - 1) == last - (end - begin) - 1)
                begin--;
            if (last >= 0)
                yield return One(lines, last - (end - begin), end - begin + 1);
            end = begin - 1;
        }
    }
}
