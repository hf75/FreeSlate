using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// A sort as an edit that moves cells, for what goes with the cells (measured, tests/corpus/xlsx/questions/sort
/// 14-moving): notes and hyperlinks go where their cells go, as formats do; formats by condition and validations stay
/// where they are, as do the references of formulas to the cells sorted (a sort moves values, not the cells formulas
/// name).
/// </summary>
sealed class SortEdit(Worksheet sheet, RangeRef data, bool rows, Dictionary<int, int> lines) : CellEdit(sheet)
{
    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single) => Fate.Kept;

    public override bool Place(ref Worksheet sheet, ref int row, ref int column)
    {
        if (!ReferenceEquals(sheet, Sheet) || !data.Contains(row, column))
            return true;
        if (rows && lines.TryGetValue(row, out var to))
            row = to;
        else if (!rows && lines.TryGetValue(column, out to))
            column = to;
        return true;
    }

    /// <summary>Notes, threaded comments and hyperlinks of the cells sorted go to the cells' new places.</summary>
    public void Apply()
    {
        CommentEdits.Rewrite(this);
        Links();
    }

    /// <summary>
    /// Hyperlinks go with their cells; one over cells of several lines that move is cut into a link of each line, the
    /// part outside the range sorted stays.
    /// </summary>
    void Links()
    {
        foreach (var section in Sheet.Sections.Where(s => s.Name == "hyperlinks" && s.Markup != null).ToList())
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element)
                continue;
            var changed = false;
            foreach (var link in element.Elements().Where(e => e.Name.LocalName == "hyperlink").ToList())
            {
                if ((string?)link.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var area) || area.Intersect(data) is not { } inner)
                    continue;
                var (first, last) = rows ? (inner.Row, inner.LastRow) : (inner.Column, inner.LastColumn);
                var moves = false;
                for (var line = first; line <= last && !moves; line++)
                    moves = lines.ContainsKey(line);
                if (!moves)
                    continue;
                foreach (var rest in Outside(area, inner))
                    link.AddBeforeSelf(Copy(link, rest));
                for (var line = first; line <= last; line++)
                {
                    var to = lines.GetValueOrDefault(line, line);
                    link.AddBeforeSelf(Copy(link, rows ? inner with { Row = to, LastRow = to } : inner with { Column = to, LastColumn = to }));
                }
                link.Remove();
                changed = true;
            }
            if (!changed)
                continue;
            if (!element.Elements().Any())
                Sheet.Sections.Remove(section);
            else
                section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }

        static XElement Copy(XElement link, RangeRef area)
        {
            var copy = new XElement(link);
            copy.SetAttributeValue("ref", area.ToMarkup());
            copy.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            return copy;
        }
    }

    /// <summary>The cells of an area outside a part of it, as rectangles: rows above, beside, below.</summary>
    static IEnumerable<RangeRef> Outside(RangeRef area, RangeRef inner)
    {
        if (area.Row < inner.Row)
            yield return area with { LastRow = inner.Row - 1 };
        if (area.Column < inner.Column)
            yield return new RangeRef(inner.Row, area.Column, inner.LastRow, inner.Column - 1);
        if (area.LastColumn > inner.LastColumn)
            yield return new RangeRef(inner.Row, inner.LastColumn + 1, inner.LastRow, area.LastColumn);
        if (area.LastRow > inner.LastRow)
            yield return area with { Row = inner.LastRow + 1 };
    }
}
