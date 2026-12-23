using System.Globalization;
using System.Xml.Linq;
using static FreeSlate.Xlsx.Xls.PivotNumbers;

namespace FreeSlate.Xlsx.Xls;

// The areas of pivot tables, which their formats, selections, sorts and calculated items are of, and the formulas of what is
// calculated.
sealed partial class LaterParts
{
    /// <summary>An area as Excel 97 has it ([MS-XLS] 2.4.301 SxRule, 2.4.285 SxFilt, 2.4.291 SxItm); null where none begins here.</summary>
    static XElement? Area(RecordReader reader)
    {
        if (reader.Take(Rt.SxRule) is not { } rule)
            return null;
        // Of the word the format calls reserved Excel 2007 and later use a bit (measured).
        var (position, field, marks, lines, count) = (rule.U8(), rule.U8(), rule.U16(), rule.U16(), rule.U16());
        // The data fields are the field before none.
        var area = Area(marks, field >= 0xFE ? field - 0x100 : field, position == 0xFF ? -1 : position, (marks & 0x100) != 0 ? Offset(rule) : null, (lines & 2) != 0);
        for (; count > 0 && reader.Take(Rt.SxFilt) is { } filter; count--)
        {
            var (where, totals, items) = (filter.U32(), filter.U16(), filter.U16());
            Refer(area, (int)(where << 6) >> 22, (where & 0x400_0000) != 0, totals, items, items > 0 ? reader.Take(Rt.SxItm) : null);
        }
        return area;
    }

    /// <summary>An area as versions since 2007 have it ([MS-XLS] 2.4.273.77 to 2.4.273.99), from the head of its class on; the place moves to the last of its records.</summary>
    static XElement? Area(List<(int Kind, int What, BiffRecord Data)> additions, ref int at)
    {
        XElement? area = null;
        (int Field, bool Selected, int Totals, int Items)? filter = null;
        for (; at < additions.Count; at++)
        {
            var (kind, what, data) = additions[at];
            switch (kind, what)
            {
                case (OfRule, 0x13):
                    data.Skip(6);
                    var (marks, lines) = ((int)data.U32(), data.U16());
                    var offset = Offset(data);
                    data.Skip(4);
                    var (position, field) = (data.I32(), data.I32());
                    area = Area(marks, field, position, (marks & 0x100) != 0 ? offset : null, (lines & 2) != 0);
                    break;
                case (OfRuleFilter, 0x14):
                    data.Skip(6);
                    var (where, totals) = (data.U16(), data.U16());
                    data.Skip(4);
                    filter = (data.I32(), (where & 0x10) != 0, totals, data.I32());
                    break;
                case (OfRuleFilter, 0x15) when area != null && filter is { } named:
                    data.Skip(6);
                    Refer(area, named.Field, named.Selected, named.Totals, named.Items, data);
                    filter = null;
                    break;
                case (OfRuleFilter, EndMark) when area != null && filter is { } bare:
                    Refer(area, bare.Field, bare.Selected, bare.Totals, 0, null);
                    filter = null;
                    break;
                case (OfRule, EndMark):
                    return area;
            }
        }
        return area;
    }

    /// <summary>The part of an area that is meant, counted from its first cell: rows, then columns.</summary>
    static string Offset(BiffRecord record)
    {
        var (row, lastRow, column, lastColumn) = (record.U8(), record.U8(), record.U8(), record.U8());
        return new RangeRef(row, column, Math.Max(row, lastRow), Math.Max(column, lastColumn)).ToString();
    }

    static XElement Area(int marks, int field, int position, string? offset, bool lines) =>
        Element("pivotArea", ("field", Unless(field, -1)), ("type", (marks >> 4 & 0xF) is not 1 and var kind ? Named(Areas, kind) : null), ("dataOnly", Bit(marks, 0x200, true)), ("labelOnly", Bit(marks, 0x400)),
            ("grandRow", Bit(marks, 0x800)), ("grandCol", Bit(marks, 0x1000)), ("cacheIndex", Bit(marks, 0x4000)), ("outline", lines ? null : false), ("offset", offset),
            ("collapsedLevelsAreSubtotals", Bit(marks, 0x1_0000)), ("axis", AxisOf(marks)), ("fieldPosition", Unless(position, -1)));

    static string? AxisOf(int marks) => (marks & 0xF) switch { 1 => "axisRow", 2 => "axisCol", 4 => "axisPage", 8 => "axisValues", _ => null };

    /// <summary>Adds what an area is of to it: a field, -2 for the data fields, those of its items that are meant, and which of its totals.</summary>
    static void Refer(XElement area, int field, bool selected, int totals, int count, BiffRecord? items)
    {
        var reference = Element("reference", ("field", field < 0 ? (long)(uint)field : field), ("count", 0), ("selected", selected ? null : false));
        for (var i = 0; i < Totals.Length; i++)
        {
            if ((totals & 2 << i) != 0)
                reference.SetAttributeValue(Totals[i] + "Subtotal", "1");
        }
        for (; count > 0 && items is { Remaining: >= 2 }; count--)
        {
            if (items.U16() is var item && item != NoItem)
                reference.Add(Element("x", ("v", item)));
        }
        reference.SetAttributeValue("count", reference.Elements().Count());
        if (area.Element(Main + "references") is not { } references)
            area.Add(references = Element("references"));
        references.Add(reference);
        references.SetAttributeValue("count", references.Elements().Count());
    }

    // ------------------------------------------------------------------------------------------------------------
    // Formulas

    /// <summary>A formula over fields or items with what its tokens name ([MS-XLS] 2.4.286 SxFmla, 2.4.294 SxName, 2.4.297 SXPair).</summary>
    static PivotFormulaRead PivotFormula(RecordReader reader)
    {
        var record = reader.Take();
        var (length, count) = (record.U16(), record.U16());
        var formula = new XlsFormula(record.Bytes(length).ToArray(), []);
        var terms = new List<PivotTerm>();
        for (; count > 0 && reader.Take(Rt.SxName) is { } name; count--)
        {
            name.Skip(2);
            var term = new PivotTerm(name.I16(), -1, false, false);
            name.Skip(2);
            for (var pairs = name.U16(); pairs > 0 && reader.Take(Rt.SxPair) is { } pair; pairs--)
            {
                var (field, item) = (pair.U16(), pair.I16());
                pair.Skip(2);
                var marks = pair.U16();
                term = new PivotTerm(field, item, (marks & 8) != 0, (marks & 0x10) != 0);
            }
            terms.Add(term);
        }
        return new(formula, terms);
    }

    /// <summary>
    /// The formula as text: fields by their names, items with their field as Field[Item], which Excel names even in the
    /// formulas of the field's own items, or by their place as Field[2] and Field[-1]. What the data have not is #NAME?.
    /// </summary>
    string PivotText(PivotRead pivot, PivotFormulaRead formula) => Decoder.Text(formula.Formula, number =>
    {
        if (number >= formula.Terms.Count || formula.Terms[(int)number] is not { Field: >= 0 } term || term.Field >= pivot.Fields.Count)
            return "#NAME?";
        var field = pivot.Fields[term.Field];
        var text = Pivot.PivotFormula.Quoted(field.Name);
        if (term.Placed)
            return $"{text}[{(term.Relative ? term.Item.ToString("+0;-0;+0", CultureInfo.InvariantCulture) : Said(term.Item + 1))}]";
        if (term.Item < 0)
            return text;
        return term.Item < field.Items.Count ? $"{text}[{Pivot.PivotFormula.Quoted(field.Items[term.Item].ToCell().ToString())}]" : "#NAME?";
    }) ?? "#NAME?";
}
