using System.Xml.Linq;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Editing;

// Rules that stand in a sheet's extensions go along with cells as the others do: formats by condition with the icons and bars Excel has had since 2010 or with formulas that name other sheets,
// validations that name other sheets (a list that is on another sheet).
static partial class RangeEditor
{
    const string NewerConditions = "x14:conditionalFormatting", NewerValidations = "x14:dataValidation";

    /// <summary>The formats by condition and the validations of a section of the sheet, each with its kind.</summary>
    static List<(XElement Rule, string Kind)> Ruled(SheetSection section)
    {
        if (section.Name == "extLst" && !section.Markup!.Contains("conditionalFormatting ", StringComparison.Ordinal) && !section.Markup.Contains("conditionalFormatting>", StringComparison.Ordinal)
            && !section.Markup.Contains("dataValidation ", StringComparison.Ordinal) || SheetMarkup.Parse(section.Markup!) is not { } element)
            return [];
        return section.Name switch
        {
            "conditionalFormatting" => [(element, section.Name)],
            "dataValidations" => [.. element.Elements().Where(e => e.Name.LocalName == "dataValidation").Select(e => (e, section.Name))],
            _ => [.. element.Descendants().Where(e => e.Name.NamespaceName == SheetSections.X14 && e.Name.LocalName is "conditionalFormatting" or "dataValidation" && (string?)e.Attribute("pivot") is not ("1" or "true"))
                .Select(e => (e, e.Name.LocalName == "dataValidation" ? NewerValidations : NewerConditions))],
        };
    }

    /// <summary>The cells of a format by condition or a validation: an attribute, in the sheet's extensions an element.</summary>
    static string? Where(XElement rule) => (string?)rule.Attribute("sqref") ?? Child(rule, "sqref")?.Value;

    static void SetWhere(XElement rule, IReadOnlyList<RangeRef> ranges)
    {
        if (Child(rule, "sqref") is { } place)
            place.Value = SheetMarkup.Sqref(ranges);
        else
            rule.SetAttributeValue("sqref", SheetMarkup.Sqref(ranges));
    }

    /// <summary>Takes from a copy of a rule where it holds and the ids that tell it from others.</summary>
    static void Unplaced(XElement rule)
    {
        rule.SetAttributeValue("sqref", null);
        rule.Elements().Where(e => e.Name.LocalName == "sqref").Remove();
        rule.Elements().Where(e => e.Name.LocalName == "cfRule").Attributes("id").Remove();
        rule.Descendants().Where(e => e.Name.LocalName == "id" && e.Name.NamespaceName == SheetSections.X14).Remove();
    }

    /// <summary>The formulas of a format by condition, of the older kind or of the newer.</summary>
    static List<SheetMarkup.Holder> RuleFormulas(XElement format) => format.Name.NamespaceName != SheetSections.X14 ? SheetMarkup.Formulas(format)
        : [.. format.Elements().Where(e => e.Name.LocalName == "cfRule").SelectMany(r => r.Descendants().Where(e => e.Name.LocalName == "f")).Select(f => new SheetMarkup.Holder(f, null))];

    /// <summary>A copied rule whose other part stands in the extensions (a data bar) gets a copy of that part, for its cells and with an id of its own; without such a part it names none.</summary>
    static void CopyNewer(Worksheet sheet, XElement rule, List<Piece> pieces)
    {
        var named = rule.Descendants().Where(e => e.Name.LocalName == "id" && e.Name.NamespaceName == SheetSections.X14).ToList();
        var other = named.Count == 0 ? null : pieces.FirstOrDefault(p => p.Kind == NewerConditions && Child(p.Element, "cfRule") is { } part && string.Equals((string?)part.Attribute("id"), named[0].Value.Trim(), StringComparison.OrdinalIgnoreCase));
        if (other == null)
            rule.Elements().Where(e => e.Name.LocalName == "extLst").Remove();
        else
            named[0].Value = Put(sheet, other, null);
    }

    /// <summary>Adds the copied rules of the extensions: formats by condition behind those of the sheet, a validation to one that reads alike.</summary>
    static void AddNewer(Worksheet sheet, List<Piece> pieces, ref int priority)
    {
        foreach (var piece in pieces)
        {
            // One without a place in the order is the other part of a rule and went with that.
            if (piece.Kind == NewerConditions && Child(piece.Element, "cfRule")?.Attribute("priority") != null)
                Put(sheet, piece, ++priority);
        }
        var validations = pieces.Where(p => p.Kind == NewerValidations).ToList();
        if (validations.Count == 0)
            return;
        SheetSections.ChangeExtension(sheet, Worksheet.ValidationExtension, "dataValidations", list =>
        {
            foreach (var piece in validations)
                Join(list, piece, given: false);
            list.SetAttributeValue("count", list.Elements().Count());
        });
    }

    static string Put(Worksheet sheet, Piece piece, int? priority)
    {
        var format = new XElement(piece.Element);
        var formulas = RuleFormulas(format);
        for (var i = 0; i < formulas.Count && i < piece.Formulas.Length; i++)
        {
            if (piece.Formulas[i] != null)
                formulas[i].Set(piece.Formulas[i]!);
        }
        var rule = Child(format, "cfRule")!;
        rule.SetAttributeValue("priority", priority);
        rule.Remove();
        return sheet.AddExtended(SheetMarkup.Sqref(piece.Ranges), id =>
        {
            rule.SetAttributeValue("id", id);
            return rule;
        });
    }
}
