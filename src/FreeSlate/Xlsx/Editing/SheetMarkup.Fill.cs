using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

static partial class SheetMarkup
{
    /// <summary>
    /// The formats by condition and validations of cells that others are filled from reach over those: a rule of A3:A4
    /// filled down to A10 is one of A3:A10, one of B3 with B3:B4 filled down to B9 one of B3 B5 B7 B9 (measured). In a
    /// shared workbook they stay as they are (measured).
    /// </summary>
    /// <param name="holding">A cell the ranges have to hold for it; null for all of them.</param>
    public static void Extend(Worksheet sheet, RangeRef source, RangeRef placed, bool down, Kinds kinds, CellRef? holding = null)
    {
        if (sheet.Workbook.Refuses)
            return;
        foreach (var section in sheet.Sections.Where(s => s.Markup != null).ToList())
        {
            var wanted = section.Name switch
            {
                "conditionalFormatting" => (kinds & Kinds.Conditions) != 0,
                "dataValidations" => (kinds & Kinds.Validations) != 0,
                "extLst" => kinds != 0,
                _ => false,
            };
            if (!wanted || Parse(section.Markup!) is not { } element)
                continue;
            var changed = false;
            switch (section.Name)
            {
                case "conditionalFormatting":
                    changed = Reach((string?)element.Attribute("sqref"), s => element.SetAttributeValue("sqref", s), Formulas(element));
                    break;
                case "dataValidations":
                    foreach (var rule in Children(element, "dataValidation"))
                        changed |= Reach((string?)rule.Attribute("sqref"), s => rule.SetAttributeValue("sqref", s), [.. Children(rule, "formula1").Concat(Children(rule, "formula2")).Select(f => new Holder(f, null))]);
                    break;
                default:
                    foreach (var rule in element.Descendants().Where(e => e.Name.NamespaceName.Contains("2009", StringComparison.Ordinal)).ToList())
                    {
                        var condition = rule.Name.LocalName == "conditionalFormatting" && (kinds & Kinds.Conditions) != 0;
                        if (!condition && (rule.Name.LocalName != "dataValidation" || (kinds & Kinds.Validations) == 0) || Children(rule, "sqref").FirstOrDefault() is not { } sqref)
                            continue;
                        var formulas = condition
                            ? Children(rule, "cfRule").SelectMany(r => r.Descendants().Where(e => e.Name.LocalName == "f"))
                            : Children(rule, "formula1").Concat(Children(rule, "formula2")).SelectMany(f => Children(f, "f"));
                        changed |= Reach(sqref.Value, s => sqref.Value = s, [.. formulas.Select(f => new Holder(f, null))]);
                    }
                    break;
            }
            if (changed)
                section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }

        bool Reach(string? text, Action<string> set, List<Holder> formulas)
        {
            if (text == null || !RangeRef.TryParseList(text, out var ranges) || ranges.Count == 0)
                return false;
            var added = ranges.Where(r => holding is not { } cell || r.Contains(cell.Row, cell.Column)).Select(r => r.Intersect(source)).OfType<RangeRef>().SelectMany(part => Spread(part, source, placed, down)).Where(cells => !ranges.Any(r => r.Contains(cells))).ToList();
            if (added.Count == 0)
                return false;
            var all = Blocks.Merge([.. ranges, .. added]);
            var (top, left) = (ranges.Min(r => r.Row), ranges.Min(r => r.Column));
            var (newTop, newLeft) = (all.Min(r => r.Row), all.Min(r => r.Column));
            if ((top, left) != (newTop, newLeft))
            {
                foreach (var formula in formulas)
                {
                    if (formula.Text.Length > 0 && FormulaParser.TryParse(formula.Text, top, left) is { } parsed)
                        formula.Set(FormulaWriter.Write(parsed, newTop, newLeft));
                }
            }
            set(Sqref(all));
            return true;
        }
    }

    /// <summary>The cells filled from a part of the source: one range where the part takes every line of it, else one for each time it comes again.</summary>
    static IEnumerable<RangeRef> Spread(RangeRef part, RangeRef source, RangeRef placed, bool down)
    {
        if (down ? part.Rows == source.Rows : part.Columns == source.Columns)
        {
            yield return down ? part with { Row = placed.Row, LastRow = placed.LastRow } : part with { Column = placed.Column, LastColumn = placed.LastColumn };
            yield break;
        }
        var count = down ? source.Rows : source.Columns;
        var length = down ? placed.Rows : placed.Columns;
        var onwards = down ? placed.Row > source.Row : placed.Column > source.Column;
        for (var block = 1; (block - 1) * (long)count < length; block++)
        {
            var by = (onwards ? block : -block) * count;
            var there = down ? part with { Row = part.Row + by, LastRow = part.LastRow + by } : part with { Column = part.Column + by, LastColumn = part.LastColumn + by };
            if (there.Intersect(placed) is { } cells)
                yield return cells;
        }
    }
}
