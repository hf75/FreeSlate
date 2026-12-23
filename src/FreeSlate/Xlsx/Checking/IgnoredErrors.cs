using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>
/// The checks a user has told Excel to ignore for some cells, which the file keeps with the sheet (ignoredErrors): areas
/// of cells with a mark for each check. The check for misleading formats came later and stands in a namespace of its own.
/// <para>
/// What is ignored belongs to the content a cell has: a new one ends it, also the same text typed again, a cell
/// cleared (of its formats too), copied over, moved, merged into another or sorted; another number format and another
/// result of its formula do not. A copy of the cell, and one of the sheet, has nothing ignored (measured, script 23).
/// </para>
/// </summary>
static class IgnoredErrors
{
    const string Section = "ignoredErrors";

    /// <summary>The namespace of the newest check's attribute (MS-XLSX, misleadingFormat).</summary>
    static readonly XNamespace Newer = "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main";

    static readonly (ErrorCheck Check, XName Name)[] Names =
    [
        (ErrorCheck.EvaluatesToError, "evalError"), (ErrorCheck.TextDate, "twoDigitTextYear"), (ErrorCheck.NumberAsText, "numberStoredAsText"),
        (ErrorCheck.InconsistentFormula, "formula"), (ErrorCheck.OmittedCells, "formulaRange"), (ErrorCheck.UnlockedFormula, "unlockedFormula"),
        (ErrorCheck.EmptyReference, "emptyCellReference"), (ErrorCheck.InvalidData, "listDataValidation"),
        (ErrorCheck.InconsistentColumnFormula, "calculatedColumn"), (ErrorCheck.MisleadingFormat, Newer + "misleadingFormat"),
    ];

    /// <summary>The areas and what is ignored in each.</summary>
    public static List<(List<RangeRef> Ranges, ErrorCheck Checks)> Read(Worksheet sheet)
    {
        var areas = new List<(List<RangeRef>, ErrorCheck)>();
        if (SheetSections.Find(sheet, Section) is not { } element)
            return areas;
        foreach (var item in element.Elements().Where(e => e.Name.LocalName == "ignoredError"))
        {
            if ((string?)item.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges))
                continue;
            var checks = ErrorCheck.None;
            foreach (var (check, name) in Names)
            {
                if ((string?)item.Attribute(name) is "1" or "true")
                    checks |= check;
            }
            areas.Add((ranges, checks));
        }
        return areas;
    }

    public static ErrorCheck At(List<(List<RangeRef> Ranges, ErrorCheck Checks)> areas, int row, int column)
    {
        var checks = ErrorCheck.None;
        foreach (var (ranges, ignored) in areas)
        {
            if (ranges.Exists(r => r.Contains(row, column)))
                checks |= ignored;
        }
        return checks;
    }

    /// <summary>The cells of a range have a new content: nothing is ignored for them any more.</summary>
    public static void Renewed(Worksheet sheet, RangeRef range)
    {
        var areas = sheet.Ignoring;
        if (!areas.Exists(a => a.Ranges.Exists(r => r.Intersects(range))))
            return;
        var left = new List<(List<RangeRef> Ranges, ErrorCheck Checks)>();
        foreach (var (ranges, checks) in areas)
        {
            var rest = ranges.Exists(r => r.Intersects(range)) ? ranges.SelectMany(r => RangeEditor.Outside(r, range)).ToList() : ranges;
            if (rest.Count > 0)
                left.Add((rest, checks));
        }
        // Written without a look at what the sheet's other markup says, for programs that write cell after cell.
        var section = sheet.Sections.Find(s => s.Name == Section && s.Markup != null)!;
        if (left.Count == 0)
            sheet.Sections.Remove(section);
        else
        {
            var element = new XElement(XName.Get(Section, sheet.MainNamespace));
            Fill(element, left);
            section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }
        sheet.Ignoring = left;
        sheet.Changed = true;
    }

    /// <summary>
    /// What is ignored after an edit that moves cells: rows, columns and cells put in or taken out take the marks of
    /// the others along, and cells put in have none, so that an area they are put into falls apart (measured: A1:A5 is
    /// A1:A2 A4:A6 with a row put in before the third); cells moved elsewhere lose theirs, there and here.
    /// </summary>
    public static List<XElement>? After(XElement element, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var item in element.Elements().Where(e => e.Name.LocalName == "ignoredError").ToList())
        {
            if ((string?)item.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges))
                continue;
            var after = edit is LineEdit lines ? [.. ranges.SelectMany(r => Shifted(r, lines))] : edit.Cuts(sheet).Aggregate(ranges, (left, cut) => [.. left.SelectMany(r => RangeEditor.Outside(r, cut))]);
            if (after.SequenceEqual(ranges))
                continue;
            changed = true;
            if (after.Count == 0)
                item.Remove();
            else
                item.SetAttributeValue("sqref", SheetMarkup.Sqref(Joined(after)));
        }
        return !changed ? null : element.HasElements ? [element] : [];
    }

    /// <summary>Where the cells of an area are after lines are put in or taken out.</summary>
    static IEnumerable<RangeRef> Shifted(RangeRef area, LineEdit edit)
    {
        var band = edit.Rows ? new RangeRef(0, edit.BandFirst, Grid.Rows - 1, edit.BandLast) : new RangeRef(edit.BandFirst, 0, edit.BandLast, Grid.Columns - 1);
        if (area.Intersect(band) is not { } inner)
            return [area];
        var pieces = RangeEditor.Outside(area, band).ToList();
        var (first, last) = edit.Rows ? (inner.Row, inner.LastRow) : (inner.Column, inner.LastColumn);
        // Before the lines, and behind them.
        if (first < edit.At)
            pieces.Add(Lines(first, Math.Min(last, edit.At - 1)));
        var (behind, by) = edit.Insert ? (edit.At, edit.Count) : (edit.Last + 1, -edit.Count);
        if (last >= behind && Math.Max(first, behind) + by <= edit.Max)
            pieces.Add(Lines(Math.Max(first, behind) + by, Math.Min(last + by, edit.Max)));
        return pieces;

        RangeRef Lines(int from, int to) => edit.Rows ? inner with { Row = from, LastRow = to } : inner with { Column = from, LastColumn = to };
    }

    /// <summary>Has checks ignored for the cells of a range, or no longer.</summary>
    public static void Change(Worksheet sheet, RangeRef range, ErrorCheck checks, bool ignore)
    {
        var areas = sheet.Ignoring;
        // What the range had, in pieces that had the same; the rest of each area stays as it is.
        List<(RangeRef Range, ErrorCheck Checks)> pieces = [(range, ErrorCheck.None)];
        var others = new List<(List<RangeRef> Ranges, ErrorCheck Checks)>();
        foreach (var (ranges, had) in areas)
        {
            var rest = new List<RangeRef>();
            foreach (var area in ranges)
            {
                rest.AddRange(RangeEditor.Outside(area, range));
                if (area.Intersect(range) is not { } inner)
                    continue;
                for (var i = pieces.Count - 1; i >= 0; i--)
                {
                    var piece = pieces[i];
                    if (piece.Range.Intersect(inner) is not { } both)
                        continue;
                    pieces.RemoveAt(i);
                    pieces.AddRange(RangeEditor.Outside(piece.Range, inner).Select(r => (r, piece.Checks)));
                    pieces.Add((both, piece.Checks | had));
                }
            }
            if (rest.Count > 0)
                others.Add((rest, had));
        }
        foreach (var (piece, had) in pieces)
        {
            var now = ignore ? had | checks : had & ~checks;
            if (now == ErrorCheck.None)
                continue;
            if (others.FindIndex(o => o.Checks == now) is >= 0 and var at)
                others[at] = ([.. others[at].Ranges, piece], now);
            else
                others.Add(([piece], now));
        }
        Write(sheet, others);
    }

    static void Write(Worksheet sheet, List<(List<RangeRef> Ranges, ErrorCheck Checks)> areas) => SheetSections.Change(sheet, Section, element =>
    {
        element.Elements().Where(e => e.Name.LocalName == "ignoredError").Remove();
        Fill(element, areas);
    });

    static void Fill(XElement element, List<(List<RangeRef> Ranges, ErrorCheck Checks)> areas)
    {
        foreach (var (ranges, checks) in areas)
        {
            var item = new XElement(element.Name.Namespace + "ignoredError", new XAttribute("sqref", SheetMarkup.Sqref(Joined(ranges))));
            foreach (var (check, name) in Names)
            {
                if ((checks & check) == 0)
                    continue;
                // The prefix Excel writes.
                if (name.Namespace == Newer)
                    item.SetAttributeValue(XNamespace.Xmlns + "x16r3", Newer.NamespaceName);
                item.SetAttributeValue(name, "1");
            }
            element.Add(item);
        }
    }

    /// <summary>Rectangles that lie side by side as one.</summary>
    static List<RangeRef> Joined(List<RangeRef> ranges)
    {
        var list = new List<RangeRef>(ranges);
        // Many of them stay as they are: each is held against each other.
        for (var again = list.Count < 1000; again;)
        {
            again = false;
            for (var i = 0; i < list.Count; i++)
            {
                for (var j = list.Count - 1; j > i; j--)
                {
                    var (a, b) = (list[i], list[j]);
                    var beside = a.Row == b.Row && a.LastRow == b.LastRow && (a.LastColumn + 1 == b.Column || b.LastColumn + 1 == a.Column);
                    var below = a.Column == b.Column && a.LastColumn == b.LastColumn && (a.LastRow + 1 == b.Row || b.LastRow + 1 == a.Row);
                    if (!beside && !below)
                        continue;
                    list[i] = new RangeRef(Math.Min(a.Row, b.Row), Math.Min(a.Column, b.Column), Math.Max(a.LastRow, b.LastRow), Math.Max(a.LastColumn, b.LastColumn));
                    list.RemoveAt(j);
                    again = true;
                }
            }
        }
        return list;
    }
}
