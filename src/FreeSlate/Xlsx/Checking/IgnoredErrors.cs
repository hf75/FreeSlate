using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Checking;

/// <summary>
/// The checks a user has told Excel to ignore for some cells, which the file keeps with the sheet (ignoredErrors): areas
/// of cells with a mark for each check. The check for misleading formats came later and stands in a namespace of its own.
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

    /// <summary>Has checks ignored for the cells of a range, or no longer.</summary>
    public static void Change(Worksheet sheet, RangeRef range, ErrorCheck checks, bool ignore)
    {
        var areas = Read(sheet);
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
                others[at].Ranges.Add(piece);
            else
                others.Add(([piece], now));
        }
        Write(sheet, others);
    }

    static void Write(Worksheet sheet, List<(List<RangeRef> Ranges, ErrorCheck Checks)> areas) => SheetSections.Change(sheet, Section, element =>
    {
        element.Elements().Where(e => e.Name.LocalName == "ignoredError").Remove();
        foreach (var (ranges, checks) in areas)
        {
            var item = new XElement(element.Name.Namespace + "ignoredError", new XAttribute("sqref", SheetMarkup.Sqref(Joined(ranges))));
            foreach (var (check, name) in Names)
            {
                if ((checks & check) != 0)
                    item.SetAttributeValue(name, "1");
            }
            element.Add(item);
        }
    });

    /// <summary>Rectangles that lie side by side as one.</summary>
    static List<RangeRef> Joined(List<RangeRef> ranges)
    {
        var list = new List<RangeRef>(ranges);
        for (var again = true; again;)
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
