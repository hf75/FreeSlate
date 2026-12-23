using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// The rules of a sheet's conditional formats one by one, as Excel's Rules Manager has them: taken away, put into another
// order, given to other cells and changed.
public sealed partial class Worksheet
{
    /// <summary>
    /// Takes a rule away from all its cells. A rule is one that <see cref="ConditionalRules"/> gave and that stands there still; the numbers of the
    /// others stay as they are.
    /// </summary>
    public void RemoveConditionalFormat(ConditionalFormat format)
    {
        var rules = Managed(format, out var at);
        Take(rules, at);
        MarkupChanged();
        Touch();
    }

    /// <summary>
    /// Gives a rule another place in the order the rules are looked at: the number it has then, 1 for the first; one beyond the last puts it behind all others.
    /// The rules from that number on count one more (measured: the third of three given 1 leaves the others 2 and 3).
    /// </summary>
    /// <returns>The rule as it stands now.</returns>
    public ConditionalFormat MoveConditionalFormat(ConditionalFormat format, int priority) => MoveConditionalFormat(format, priority, false);

    /// <param name="exactly">Whether a number beyond the last stays as it is: so it does where a macro gives it (measured).</param>
    internal ConditionalFormat MoveConditionalFormat(ConditionalFormat format, int priority, bool exactly)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(priority, 1);
        var rules = Managed(format, out var at);
        static int Of(XElement rule) => (int)(SheetSections.Number(rule, "priority") ?? 0);
        if (!exactly)
            priority = Math.Min(priority, 1 + rules.Where((_, i) => i != at).Select(r => Of(r.Rule)).DefaultIfEmpty(0).Max());
        for (var i = 0; i < rules.Count; i++)
        {
            if (i != at && rules[i].Rule.Attribute("priority") != null && Of(rules[i].Rule) >= priority)
                rules[i].Rule.SetAttributeValue("priority", (Of(rules[i].Rule) + 1).ToString(CultureInfo.InvariantCulture));
        }
        rules[at].Rule.SetAttributeValue("priority", priority.ToString(CultureInfo.InvariantCulture));
        Pivot.PivotConditions.Renumber(this, p => p == format.Priority ? priority : p >= priority ? p + 1 : p);
        foreach (var (section, root) in rules.Select(r => (r.Section, r.Root)).Distinct().ToList())
            Store(section, root);
        MarkupChanged();
        Touch();
        return format with { Priority = priority };
    }

    /// <summary>
    /// Gives a rule other cells (Excel's "Applies to"), one range or several ("A1:A9,C1:C9"). Its formulas read from the new first cell as they read from the old one
    /// (measured: A1=C1 of A1:A5 given to B3:B6 is B3=D3); its place in the order stays. A rule of a pivot table takes other values of the table.
    /// </summary>
    /// <returns>The rule as it stands now.</returns>
    public ConditionalFormat SetConditionalRanges(ConditionalFormat format, string ranges)
    {
        var cells = Ranges(ranges);
        foreach (var range in cells)
            Checked(range);
        var rules = Managed(format, out var at);
        // A rule of a pivot table is one for parts of it: it goes to other values of the table and not to cells beside them, one of
        // the sheet does not go to values of a table (measured: p34, "other cells of the table" and those after it).
        var table = Pivot.PivotConditions.Of(this, cells);
        if (OfTable(rules[at].Format) != (table != null))
            throw new InvalidOperationException(Refusals.Pivot);
        var (from, to) = (new CellRef(format.Ranges.Min(r => r.Row), format.Ranges.Min(r => r.Column)), new CellRef(cells.Min(r => r.Row), cells.Min(r => r.Column)));
        var where = SheetMarkup.Sqref(cells);
        var rule = rules[at].Rule;
        foreach (var part in rule.Descendants().ToList())
        {
            if (part.Name.LocalName is "formula" or "f")
                part.Value = FormulaText.At(new Formula(part.Value, from.Row, from.Column), to.Row, to.Column);
            else if (part.Name.LocalName == "cfvo" && part.Attribute("val") is { } value && (string?)part.Attribute("type") is "formula" or "num" or "percent" or "percentile")
                value.Value = FormulaText.At(new Formula(value.Value, from.Row, from.Column), to.Row, to.Column);
        }
        // The two parts of a data bar go together, and both leave the rules they stood with.
        var parts = Twins(rules, at).Select(i => (rules[i].Rule, rules[i].Section, rules[i].Root)).ToList();
        if (table != null)
            Pivot.PivotConditions.Remove(this, rule);
        foreach (var (element, section, root) in parts)
        {
            element.Remove();
            Store(section, root);
        }
        foreach (var (element, _, _) in parts)
        {
            if (element.Name.NamespaceName == SheetSections.X14)
                SheetSections.ChangeExtension(this, ConditionExtension, "conditionalFormattings", list => PutExtended(list, element, where, table != null));
            else if (table != null)
                PutPivot(element, where);
            else
                PutRule(element, where);
        }
        if (table != null)
            Pivot.PivotConditions.Given(table, cells, format.Priority, rule.Name.NamespaceName == SheetSections.X14 ? (string?)rule.Attribute("id") : null, format.Rule.Kind == ConditionKind.Top);
        MarkupChanged();
        Touch();
        return ConditionalRules.First(r => r.Priority == format.Priority && r.Ranges.SequenceEqual(cells));
    }

    /// <summary>Puts another rule in the place of one: its cells and its place in the order stay.</summary>
    /// <returns>The rule as it stands now.</returns>
    public ConditionalFormat ReplaceConditionalFormat(ConditionalFormat format, ConditionalRule rule)
    {
        var rules = Managed(format, out var at);
        var first = CheckRule(rule, format.Ranges);
        var table = !OfTable(rules[at].Format) ? null : Pivot.PivotConditions.Of(this, format.Ranges) ?? throw new InvalidOperationException(Refusals.Pivot);
        Take(rules, at);
        var id = WriteRule(rule, first, SheetMarkup.Sqref(format.Ranges), format.Priority, table != null);
        if (table != null)
            Pivot.PivotConditions.Given(table, format.Ranges, format.Priority, id, rule.Kind == ConditionKind.Top);
        MarkupChanged();
        Touch();
        return ConditionalRules.Last(r => r.Priority == format.Priority && r.Ranges.SequenceEqual(format.Ranges));
    }

    /// <summary>The sheet's rules, and which of them one is that was listed before.</summary>
    List<(XElement Rule, XElement Format, SheetSection Section, XElement Root)> Managed(ConditionalFormat format, out int at)
    {
        ArgumentNullException.ThrowIfNull(format);
        Formattable("formatCells");
        Refusals.Unshared(Workbook);
        var rules = RuleElements().ToList();
        at = format.Place;
        if ((uint)at >= (uint)rules.Count || (int)(SheetSections.Number(rules[at].Rule, "priority") ?? 0) != format.Priority
            || !RangeRef.TryParseList(CellsOf(rules[at].Format) ?? "", out var cells) || !cells.SequenceEqual(format.Ranges))
        {
            throw new InvalidOperationException("The sheet does not have this rule any more.");
        }
        return rules;
    }

    static bool OfTable(XElement format) => (string?)format.Attribute("pivot") is "1" or "true";

    static string? CellsOf(XElement format) => (string?)format.Attribute("sqref") ?? format.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value;

    /// <summary>The places of a rule's elements: a data bar has one in each part of the markup, tied together by an id.</summary>
    static List<int> Twins(List<(XElement Rule, XElement Format, SheetSection Section, XElement Root)> rules, int at)
    {
        List<int> places = [at];
        if (rules[at].Rule.Descendants().FirstOrDefault(e => e.Name.LocalName == "id")?.Value is { } id && rules.FindIndex(r => r.Rule.Attribute("priority") == null && string.Equals((string?)r.Rule.Attribute("id"), id, StringComparison.OrdinalIgnoreCase)) is >= 0 and var twin)
            places.Add(twin);
        return places;
    }

    void Take(List<(XElement Rule, XElement Format, SheetSection Section, XElement Root)> rules, int at)
    {
        if (OfTable(rules[at].Format))
            Pivot.PivotConditions.Remove(this, rules[at].Rule);
        foreach (var place in Twins(rules, at))
        {
            rules[place].Rule.Remove();
            Store(rules[place].Section, rules[place].Root);
        }
    }

    /// <summary>Writes a part of the markup whose rules changed, without the lists nothing is left in.</summary>
    void Store(SheetSection section, XElement root)
    {
        foreach (var format in root.DescendantsAndSelf().Where(e => e.Name.LocalName == "conditionalFormatting" && !e.Elements().Any(r => r.Name.LocalName == "cfRule")).ToList())
        {
            for (var empty = format; empty != null;)
            {
                var around = empty.Parent;
                if (around == null)
                {
                    Sections.Remove(section);
                    return;
                }
                empty.Remove();
                empty = around.HasElements ? null : around;
            }
        }
        section.Markup = root.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>
    /// The text a rule seeks by a formula, as a rule is given it ("=$D$1"), of the formula Excel writes for the rule: that text stands in it alone
    /// (NOT(ISERROR(SEARCH($D$1,A1)))) or twice (LEFT(A1,LEN($D$1))=$D$1); null where the formula is another.
    /// </summary>
    static string? SoughtBy(ConditionKind kind, string formula)
    {
        switch (kind)
        {
            case ConditionKind.Contains or ConditionKind.NotContains:
                var (start, end) = kind == ConditionKind.Contains ? ("NOT(ISERROR(SEARCH(", ")))") : ("ISERROR(SEARCH(", "))");
                if (formula.StartsWith(start, StringComparison.OrdinalIgnoreCase) && formula.EndsWith(end, StringComparison.Ordinal) && formula.LastIndexOf(',') is var comma && comma > start.Length)
                    return "=" + formula[start.Length..comma];
                break;
            case ConditionKind.BeginsWith or ConditionKind.EndsWith:
                if (formula.IndexOf(",LEN(", StringComparison.OrdinalIgnoreCase) is > 0 and var at && formula[(at + 5)..] is var twice && twice.Length > 4 && (twice.Length - 3) / 2 is var length
                    && twice == twice[..length] + "))=" + twice[..length])
                    return "=" + twice[..length];
                break;
        }
        return null;
    }
}
