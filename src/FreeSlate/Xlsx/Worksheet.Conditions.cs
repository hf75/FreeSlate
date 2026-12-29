using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using CellBorder = Styles.CellBorder;

// Conditional formats: rules added, listed and taken away.
public sealed partial class Worksheet
{
    const string ConditionExtension = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
    const string BarExtension = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";

    static readonly string[] ThresholdNames = ["min", "max", "autoMin", "autoMax", "num", "percent", "percentile", "formula"];
    static readonly string[] AxisNames = ["automatic", "middle", "none"];
    static readonly string[] DirectionNames = ["context", "leftToRight", "rightToLeft"];
    static readonly string[] PeriodNames = ["today", "yesterday", "tomorrow", "last7Days", "thisWeek", "lastWeek", "nextWeek", "thisMonth", "lastMonth", "nextMonth"];

    /// <summary>
    /// Gives cells a conditional format: what a rule makes of the cells it holds for. The rules of a sheet are looked at
    /// in the order they were given, a rule given first before all others; of two that change the same, the earlier
    /// one counts.
    /// </summary>
    public void AddConditionalFormat(RangeRef range, ConditionalRule rule, bool first = false) => AddConditionalFormat([range], rule, first);

    /// <summary>
    /// Gives cells a conditional format, those of one range ("A1:B9") or of several ("A1:A9,C1:C9"): the rule looks at them
    /// all together, and its formulas are written for the first cell of the block that holds them.
    /// </summary>
    public void AddConditionalFormat(string ranges, ConditionalRule rule, bool first = false)
    {
        var parts = Ranges(ranges);
        // Excel gives values of a pivot table a rule only as one range (measured: p4, "cells here and there").
        if (parts.Count > 1 && Pivot.PivotConditions.Of(this, parts) != null)
            throw new InvalidOperationException(Refusals.Pivot);
        AddConditionalFormat(parts, rule, first);
    }

    /// <param name="given">The priority where the caller counts the rules himself, one who gives thousands of them: to look through all that are there for each would take long.</param>
    internal void AddConditionalFormat(IReadOnlyList<RangeRef> ranges, ConditionalRule rule, bool first, int? given = null)
    {
        ArgumentNullException.ThrowIfNull(rule);
        foreach (var range in ranges)
            Checked(range);
        Formattable("formatCells");
        Refusals.Unshared(Workbook);
        var (at, where) = (CheckRule(rule, ranges), SheetMarkup.Sqref(ranges));
        // Values of a pivot table get the rule by the parts of the table they are, which the table keeps.
        var table = Pivot.PivotConditions.Of(this, ranges);
        var priority = given ?? 1 + Priorities().DefaultIfEmpty(0).Max();
        if (first)
        {
            ShiftPriorities();
            priority = 1;
        }
        var id = WriteRule(rule, at, where, priority, table != null);
        if (table != null)
            Pivot.PivotConditions.Given(table, ranges, priority, id, rule.Kind == ConditionKind.Top);
        MarkupChanged();
        Touch();
    }

    /// <summary>Refuses a rule Excel would not take; gives the cell its formulas are written for.</summary>
    CellRef CheckRule(ConditionalRule rule, IReadOnlyList<RangeRef> ranges)
    {
        ArgumentNullException.ThrowIfNull(rule);
        if (rule.Fault() is { } fault)
            throw new ArgumentException(fault, nameof(rule));
        rule.Look?.Check();
        var at = new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
        foreach (var formula in new[] { rule.First, rule.Second, rule.Text is ['=', .. var text] ? text : null })
        {
            if (formula == null)
                continue;
            if (FormulaParser.TryParse(formula, at.Row, at.Column) == null)
                throw new FormatException($"'{formula}' is no formula.");
            Workbook.CheckNoLink(formula, at.Row, at.Column);
        }
        return at;
    }

    /// <summary>Whether a formula of a rule names cells of another sheet: such a rule stands in the newer part of the sheet's markup alone (measured).</summary>
    bool NamesOthers(ConditionalRule rule, CellRef at)
    {
        return Formulas(rule).Any(f => f != null && f.Contains('!') && FormulaParser.TryParse(f, at.Row, at.Column) is { } parts
            && Mentions.Of(parts).Sheets.Exists(s => s.Book != null || s.Last != null || !string.Equals(s.First, Name, StringComparison.OrdinalIgnoreCase)));
    }

    /// <summary>Writes a rule for cells into the part of the sheet's markup it belongs to.</summary>
    /// <param name="pivot">Whether the cells are values of a pivot table: its rules stand by themselves, and are marked so.</param>
    /// <returns>The id of a rule that stands in the newer part alone; null for others.</returns>
    string? WriteRule(ConditionalRule rule, CellRef at, string where, int priority, bool pivot = false)
    {
        rule = Plainly(rule);
        var cell = at.ToString();
        XNamespace main = MainNamespace;
        var made = new XElement(main + "cfRule");
        void Set(string name, string? value) => made.SetAttributeValue(name, value);
        void Formula(string text) => made.Add(new XElement(main + "formula", Workbook.Prefixed(text, this, at.Row, at.Column)));
        // Three sets and the picking of icons came with Excel 2010, as did rules that name cells of other sheets: the newer part of the markup holds them.
        // A text that is a formula's stands there too, whatever cells it names (measured).
        var newer = NamesOthers(rule, at) || rule.Text is ['=', ..] || rule.Icons is { } icons && (IconSetLook.IsNewer(icons.Set) || icons.Picks.Count > 0);
        Set("type", TypeOf(rule));
        var look = rule.Kind is not (ConditionKind.ColorScale or ConditionKind.DataBar or ConditionKind.Icons) && rule.Look is { } given && given.Parts != FormatParts.None ? rule.Look : null;
        if (look != null && !newer)
            Set("dxfId", Workbook.Styles.AddDifferentialFormat(Stylesheet.Differential(look, Workbook.Styles)).ToString(CultureInfo.InvariantCulture));
        Set("priority", priority.ToString(CultureInfo.InvariantCulture));
        Set("stopIfTrue", rule.StopIfTrue ? "1" : null);
        switch (rule.Kind)
        {
            case ConditionKind.Cell:
                Set("operator", OperatorNames[(int)rule.Operator]);
                Formula(rule.First!);
                if (rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween)
                    Formula(rule.Second!);
                break;
            case ConditionKind.Formula:
                Formula(rule.First!);
                break;
            case ConditionKind.Contains or ConditionKind.NotContains or ConditionKind.BeginsWith or ConditionKind.EndsWith:
                Set("operator", rule.Kind switch { ConditionKind.Contains => "containsText", ConditionKind.NotContains => "notContains", ConditionKind.BeginsWith => "beginsWith", _ => "endsWith" });
                // A text by a formula is not written as the rule's text.
                Set("text", rule.Text!.StartsWith('=') ? null : rule.Text);
                Formula(RuleFormula(rule, cell)!);
                break;
            case ConditionKind.Period:
                Set("timePeriod", PeriodNames[(int)rule.Period]);
                Formula(RuleFormula(rule, cell)!);
                break;
            case ConditionKind.Blanks or ConditionKind.NoBlanks or ConditionKind.Errors or ConditionKind.NoErrors:
                Formula(RuleFormula(rule, cell)!);
                break;
            case ConditionKind.Top:
                Set("percent", rule.Percent ? "1" : null);
                Set("bottom", rule.Bottom ? "1" : null);
                Set("rank", rule.Rank.ToString(CultureInfo.InvariantCulture));
                break;
            case ConditionKind.Average:
                Set("aboveAverage", rule.Below ? "0" : null);
                Set("equalAverage", rule.OrEqual ? "1" : null);
                Set("stdDev", rule.Deviations > 0 ? rule.Deviations.ToString(CultureInfo.InvariantCulture) : null);
                break;
            case ConditionKind.ColorScale:
                var space = newer ? XNamespace.Get(SheetSections.X14) : main;
                made.Add(new XElement(space + "colorScale", rule.Colors.Select(c => Limit(space, c.At, newer)), rule.Colors.Select(c => Color(space, "color", c.Color))));
                break;
            case ConditionKind.DataBar:
                if (newer)
                    made.Add(BarElement(rule.Bar!, whole: true));
                else
                    AddBar(made, where, rule.Bar!, pivot);
                break;
            case ConditionKind.Icons:
                made.Add(IconElement(newer ? XNamespace.Get(SheetSections.X14) : main, rule.Icons!, newer));
                break;
        }
        if (newer)
            return AddExtended(where, id => Newer(made, id, look, rule.Text is ['=', .. var text] ? text : null), pivot);
        if (pivot)
            PutPivot(made, where);
        else
            PutRule(made, where);
        return null;
    }

    /// <summary>Puts a rule for values of a pivot table into the sheet's markup: it stands by itself, and is marked so.</summary>
    void PutPivot(XElement made, string where)
    {
        XNamespace main = MainNamespace;
        RangeEditor.Insert(this, "conditionalFormatting", new XElement(main + "conditionalFormatting", new XAttribute("pivot", "1"), new XAttribute("sqref", where), made).ToString(SaveOptions.DisableFormatting));
    }

    /// <summary>
    /// A rule as the newer part of the markup holds it: its formulas in elements of their own kind, a text found by a formula once more
    /// behind that (both measured), and its look within it.
    /// </summary>
    XElement Newer(XElement rule, string id, FormatChange? look, string? text)
    {
        XNamespace x14 = SheetSections.X14;
        XElement Formula(string of) => new(XName.Get("f", SheetSections.Xm), of);
        var made = new XElement(x14 + "cfRule", rule.Attributes(), new XAttribute("id", id), rule.Elements().Select(e => e.Name.LocalName == "formula" ? Formula(e.Value) : e), text != null ? Formula(text) : null);
        if (look != null)
        {
            var parts = XElement.Parse("<dxf>" + Stylesheet.Differential(look, Workbook.Styles) + "</dxf>");
            foreach (var part in parts.Descendants())
                part.Name = XName.Get(part.Name.LocalName, MainNamespace);
            made.Add(new XElement(x14 + "dxf", parts.Elements()));
        }
        return made;
    }

    /// <summary>Puts a rule into the older part of the markup: rules for the same cells stand together.</summary>
    void PutRule(XElement made, string where)
    {
        XNamespace main = MainNamespace;
        foreach (var section in Sections.Where(s => s.Name == "conditionalFormatting" && s.Markup?.Contains(where, StringComparison.Ordinal) == true))
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } format || (string?)format.Attribute("sqref") != where || (string?)format.Attribute("pivot") is "1" or "true")
                continue;
            format.Add(made);
            section.Markup = format.ToString(SaveOptions.DisableFormatting);
            return;
        }
        RangeEditor.Insert(this, "conditionalFormatting", new XElement(main + "conditionalFormatting", new XAttribute("sqref", where), made).ToString(SaveOptions.DisableFormatting));
    }

    static string TypeOf(ConditionalRule rule) => rule.Kind switch
    {
        ConditionKind.Cell => "cellIs",
        ConditionKind.Formula => "expression",
        ConditionKind.Contains => "containsText",
        ConditionKind.NotContains => "notContainsText",
        ConditionKind.BeginsWith => "beginsWith",
        ConditionKind.EndsWith => "endsWith",
        ConditionKind.Period => "timePeriod",
        ConditionKind.Blanks => "containsBlanks",
        ConditionKind.NoBlanks => "notContainsBlanks",
        ConditionKind.Errors => "containsErrors",
        ConditionKind.NoErrors => "notContainsErrors",
        ConditionKind.Top => "top10",
        ConditionKind.Average => "aboveAverage",
        ConditionKind.Duplicates => "duplicateValues",
        ConditionKind.Uniques => "uniqueValues",
        ConditionKind.ColorScale => "colorScale",
        ConditionKind.DataBar => "dataBar",
        _ => "iconSet",
    };

    /// <summary>
    /// The formula Excel writes for a rule that asks for a text, a time, blanks or errors, for the first of its cells (measured); null for a rule of another kind.
    /// </summary>
    internal static string? RuleFormula(ConditionalRule rule, string cell)
    {
        var text = rule.Text is not { } sought ? "\"\"" : sought.StartsWith('=') ? sought[1..] : DataValidation.Literal(sought);
        return rule.Kind switch
        {
            ConditionKind.Contains => $"NOT(ISERROR(SEARCH({text},{cell})))",
            ConditionKind.NotContains => $"ISERROR(SEARCH({text},{cell}))",
            ConditionKind.BeginsWith => $"LEFT({cell},LEN({text}))={text}",
            ConditionKind.EndsWith => $"RIGHT({cell},LEN({text}))={text}",
            ConditionKind.Period => PeriodFormula(rule.Period, cell),
            ConditionKind.Blanks => $"LEN(TRIM({cell}))=0",
            ConditionKind.NoBlanks => $"LEN(TRIM({cell}))>0",
            ConditionKind.Errors => $"ISERROR({cell})",
            ConditionKind.NoErrors => $"NOT(ISERROR({cell}))",
            _ => null,
        };
    }

    /// <summary>The formulas Excel writes for the times counted from today (measured).</summary>
    internal static string PeriodFormula(DatePeriod period, string cell) => period switch
    {
        DatePeriod.Today => $"FLOOR({cell},1)=TODAY()",
        DatePeriod.Yesterday => $"FLOOR({cell},1)=TODAY()-1",
        DatePeriod.Tomorrow => $"FLOOR({cell},1)=TODAY()+1",
        DatePeriod.Last7Days => $"AND(TODAY()-FLOOR({cell},1)<=6,FLOOR({cell},1)<=TODAY())",
        DatePeriod.ThisWeek => $"AND(TODAY()-ROUNDDOWN({cell},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({cell},0)-TODAY()<=7-WEEKDAY(TODAY()))",
        DatePeriod.LastWeek => $"AND(TODAY()-ROUNDDOWN({cell},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({cell},0)<(WEEKDAY(TODAY())+7))",
        DatePeriod.NextWeek => $"AND(ROUNDDOWN({cell},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({cell},0)-TODAY()<(15-WEEKDAY(TODAY())))",
        DatePeriod.ThisMonth => $"AND(MONTH({cell})=MONTH(TODAY()),YEAR({cell})=YEAR(TODAY()))",
        DatePeriod.LastMonth => $"AND(MONTH({cell})=MONTH(EDATE(TODAY(),0-1)),YEAR({cell})=YEAR(EDATE(TODAY(),0-1)))",
        _ => $"AND(MONTH({cell})=MONTH(EDATE(TODAY(),0+1)),YEAR({cell})=YEAR(EDATE(TODAY(),0+1)))",
    };

    static XElement Limit(XNamespace space, Threshold threshold, bool extended = false)
    {
        // What a bar takes by itself has no name in the older part.
        var kind = extended ? threshold.Kind : threshold.Kind switch { ThresholdKind.AutoLowest => ThresholdKind.Lowest, ThresholdKind.AutoHighest => ThresholdKind.Highest, var other => other };
        var made = new XElement(space + "cfvo", new XAttribute("type", ThresholdNames[(int)kind]));
        if (threshold.Value != null && !extended)
            made.SetAttributeValue("val", threshold.Value);
        if (threshold.Above)
            made.SetAttributeValue("gte", "0");
        if (threshold.Value != null && extended)
            made.Add(new XElement(XName.Get("f", SheetSections.Xm), threshold.Value));
        return made;
    }

    static XElement? Color(XNamespace space, string name, StyleColor? color)
    {
        if (Stylesheet.Written(name, color) is not { } written)
            return null;
        return new XElement(space + name, written.Attributes());
    }

    static XElement IconElement(XNamespace space, IconSetLook set, bool extended) => new(space + "iconSet",
        set.Set != "3TrafficLights1" ? new XAttribute("iconSet", set.Set) : null, set.ShowValue ? null : new XAttribute("showValue", "0"), set.Reverse ? new XAttribute("reverse", "1") : null,
        set.Picks.Count > 0 ? new XAttribute("custom", "1") : null, set.All().Select(t => Limit(space, t, extended)),
        set.Picks.Select(p => new XElement(space + "cfIcon", new XAttribute("iconSet", p.Set ?? "NoIcons"), new XAttribute("iconId", p.Set == null ? 0 : p.Icon - 1))));

    /// <summary>A data bar as Excel writes it: in the older part what Excel 2007 knew of bars, and in the newer one the rest, tied together by an id.</summary>
    void AddBar(XElement made, string where, DataBarLook bar, bool pivot)
    {
        XNamespace main = MainNamespace;
        XNamespace x14 = SheetSections.X14;
        made.Add(new XElement(main + "dataBar", bar.ShowValue ? null : new XAttribute("showValue", "0"), Limit(main, bar.Lowest), Limit(main, bar.Highest), Color(main, "color", bar.Color)));
        var id = AddExtended(where, id => new XElement(x14 + "cfRule", new XAttribute("type", "dataBar"), new XAttribute("id", id), BarElement(bar)), pivot);
        made.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "x14", SheetSections.X14), new XAttribute("uri", BarExtension), new XElement(x14 + "id", id))));
    }

    /// <summary>A data bar in the newer part of the markup.</summary>
    /// <param name="whole">Whether the bar stands there alone, with what the older part says of it else.</param>
    static XElement BarElement(DataBarLook bar, bool whole = false)
    {
        XNamespace x14 = SheetSections.X14;
        return new XElement(x14 + "dataBar",
            new XAttribute("minLength", bar.MinLength), new XAttribute("maxLength", bar.MaxLength), whole && !bar.ShowValue ? new XAttribute("showValue", "0") : null,
            bar.Border != null ? new XAttribute("border", "1") : null, bar.Gradient ? null : new XAttribute("gradient", "0"),
            bar.Direction != DataBarDirection.Context ? new XAttribute("direction", DirectionNames[(int)bar.Direction]) : null,
            bar.NegativeColor == null ? new XAttribute("negativeBarColorSameAsPositive", "1") : null, bar.NegativeBorder != null ? new XAttribute("negativeBarBorderColorSameAsPositive", "0") : null,
            bar.Axis != DataBarAxis.Automatic ? new XAttribute("axisPosition", AxisNames[(int)bar.Axis]) : null,
            Limit(x14, bar.Lowest, true), Limit(x14, bar.Highest, true), whole ? Color(x14, "fillColor", bar.Color) : null, Color(x14, "borderColor", bar.Border), Color(x14, "negativeFillColor", bar.NegativeColor),
            Color(x14, "negativeBorderColor", bar.NegativeBorder), bar.Axis != DataBarAxis.None ? Color(x14, "axisColor", bar.AxisColor) : null);
    }

    /// <summary>
    /// A formula without the name of the sheet it stands on: the rules of the sheet First say $A$1 where First!$A$1 was asked for (measured).
    /// </summary>
    string? Plainly(string? formula)
    {
        if (formula == null || !formula.Contains('!'))
            return formula;
        var plain = new StringBuilder();
        for (var i = 0; i < formula.Length;)
        {
            var start = i;
            if (formula[i] is '"' or '\'')
            {
                var mark = formula[i++];
                while (i < formula.Length && (formula[i] != mark || i + 1 < formula.Length && formula[i + 1] == mark))
                    i += formula[i] == mark ? 2 : 1;
                i = Math.Min(i + 1, formula.Length);
            }
            else if (char.IsLetterOrDigit(formula[i]) || formula[i] is '_')
            {
                while (i < formula.Length && (char.IsLetterOrDigit(formula[i]) || formula[i] is '_' or '.'))
                    i++;
            }
            else
            {
                plain.Append(formula[i++]);
                continue;
            }
            var word = formula[start..i];
            // The second sheet of a span ("First:Last!A1") stays, and so does one of another workbook.
            if (i < formula.Length && formula[i] == '!' && (start == 0 || formula[start - 1] is not (':' or ']')) && string.Equals(word[0] == '\'' ? word[1..^1].Replace("''", "'") : word, Name, StringComparison.OrdinalIgnoreCase))
                i++;
            else
                plain.Append(word);
        }
        return plain.ToString();
    }

    ConditionalRule Plainly(ConditionalRule rule)
    {
        if (!Formulas(rule).Any(f => f?.Contains('!') == true))
            return rule;
        Threshold Limit(Threshold limit) => limit with { Value = Plainly(limit.Value) };
        return rule with
        {
            First = Plainly(rule.First), Second = Plainly(rule.Second), Text = rule.Text is ['=', ..] ? Plainly(rule.Text) : rule.Text, Colors = [.. rule.Colors.Select(c => c with { At = Limit(c.At) })],
            Bar = rule.Bar is { } bar ? bar with { Lowest = Limit(bar.Lowest), Highest = Limit(bar.Highest) } : null, Icons = rule.Icons is { } icons ? icons with { Thresholds = [.. icons.Thresholds.Select(Limit)] } : null,
        };
    }

    static IEnumerable<string?> Formulas(ConditionalRule rule) =>
        [rule.First, rule.Second, rule.Text is ['=', .. var text] ? text : null, .. rule.Colors.Select(c => c.At.Value), rule.Bar?.Lowest.Value, rule.Bar?.Highest.Value, .. rule.Icons?.Thresholds.Select(t => t.Value) ?? []];

    /// <summary>Puts a rule into the newer part of the markup: there too rules for the same cells stand together (measured).</summary>
    static void PutExtended(XElement list, XElement made, string where, bool pivot = false)
    {
        if (!pivot && list.Elements().LastOrDefault(e => e.Name.LocalName == "conditionalFormatting" && (string?)e.Attribute("pivot") is not ("1" or "true") && CellsOf(e) == where) is { } same && same.Elements().LastOrDefault(e => e.Name.LocalName == "cfRule") is { } last)
            last.AddAfterSelf(made);
        else
            list.Add(new XElement(XName.Get("conditionalFormatting", SheetSections.X14), pivot ? new XAttribute("pivot", "1") : null, made, new XElement(XName.Get("sqref", SheetSections.Xm), where)));
    }

    /// <summary>Adds a rule to the newer part of the sheet's markup; gives the id it has there.</summary>
    internal string AddExtended(string where, Func<string, XElement> make, bool pivot = false)
    {
        var made = "";
        SheetSections.ChangeExtension(this, ConditionExtension, "conditionalFormattings", list =>
        {
            // An id no other rule has, made of the sheet and the place in the list, so that the same steps write the same file.
            var used = list.Descendants().Select(e => (string?)e.Attribute("id")).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var number = list.Elements().Count();
            do
                made = new Guid(SHA256.HashData(Encoding.UTF8.GetBytes($"{Part}#{where}#{number++}")).AsSpan(0, 16)).ToString("B").ToUpperInvariant();
            while (used.Contains(made));
            PutExtended(list, make(made), where, pivot);
        });
        return made;
    }

    /// <summary>The elements of the sheet's rules, of the older and the newer part, with the element that names their cells.</summary>
    IEnumerable<(XElement Rule, XElement Format, SheetSection Section, XElement Root)> RuleElements()
    {
        Load();
        foreach (var section in Sections.ToList())
        {
            if (section.Markup == null || section.Name is not ("conditionalFormatting" or "extLst") || !section.Markup.Contains("cfRule", StringComparison.Ordinal) || SheetMarkup.Parse(section.Markup) is not { } root)
                continue;
            foreach (var format in root.DescendantsAndSelf().Where(e => e.Name.LocalName == "conditionalFormatting"))
            {
                foreach (var rule in format.Elements().Where(e => e.Name.LocalName == "cfRule"))
                    yield return (rule, format, section, root);
            }
        }
    }

    internal IEnumerable<int> Priorities() => RuleElements().Select(r => (int)(SheetSections.Number(r.Rule, "priority") ?? 0));

    /// <summary>The rules of pivot tables among the sheet's, each with its element.</summary>
    internal List<(XElement Element, ConditionalRule Rule)> PivotRules()
    {
        var list = new List<(XElement Element, ConditionalRule Rule)>();
        var rules = RuleElements().Where(r => (string?)r.Format.Attribute("pivot") is "1" or "true").ToList();
        foreach (var (rule, _, _, _) in rules.Where(r => r.Rule.Attribute("priority") != null))
        {
            var named = rule.Descendants().FirstOrDefault(e => e.Name.LocalName == "id")?.Value;
            var twin = named == null ? null : rules.Find(r => r.Rule.Attribute("priority") == null && string.Equals((string?)r.Rule.Attribute("id"), named, StringComparison.OrdinalIgnoreCase)).Rule;
            if (ReadRule(rule, twin) is { } read)
                list.Add((rule, read));
        }
        return list;
    }

    /// <summary>Makes room for a rule before all others.</summary>
    void ShiftPriorities()
    {
        Pivot.PivotConditions.Shift(this);
        foreach (var (section, rules) in RuleElements().GroupBy(r => r.Section).Select(g => (g.Key, g.ToList())))
        {
            foreach (var rule in rules)
            {
                if (SheetSections.Number(rule.Rule, "priority") is { } priority)
                    rule.Rule.SetAttributeValue("priority", ((int)priority + 1).ToString(CultureInfo.InvariantCulture));
            }
            section.Markup = rules[0].Root.ToString(SaveOptions.DisableFormatting);
        }
    }

    /// <summary>Takes the conditional formats of cells away; other cells of the same rules keep them.</summary>
    public void ClearConditionalFormats(RangeRef range)
    {
        Checked(range);
        Formattable("formatCells");
        Refusals.Unshared(Workbook);
        Pivot.PivotConditions.Cleared(this, range);
        var edit = new Overwrite(this, range);
        SheetMarkup.Rewrite(this, edit, new ReferenceRewriter(Workbook, edit), SheetMarkup.Kinds.Conditions);
        MarkupChanged();
        Touch();
    }

    public void ClearConditionalFormats(string ranges)
    {
        foreach (var range in Ranges(ranges))
            ClearConditionalFormats(range);
    }

    /// <summary>The sheet's conditional formats in the order they are looked at.</summary>
    public IReadOnlyList<ConditionalFormat> ConditionalRules
    {
        get
        {
            var list = new List<ConditionalFormat>();
            // What the newer part says of a data bar belongs to the rule of the older one that names its id.
            var bars = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
            var rules = RuleElements().ToList();
            foreach (var (rule, _, _, _) in rules)
            {
                if ((string?)rule.Attribute("type") == "dataBar" && rule.Attribute("priority") == null && (string?)rule.Attribute("id") is { } id)
                    bars[id] = rule;
            }
            for (var place = 0; place < rules.Count; place++)
            {
                var (rule, format, _, _) = rules[place];
                if (rule.Attribute("priority") == null)
                    continue;
                var cells = (string?)format.Attribute("sqref") ?? format.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value;
                if (cells == null || !RangeRef.TryParseList(cells, out var ranges) || ranges.Count == 0)
                    continue;
                var twin = rule.Descendants().FirstOrDefault(e => e.Name.LocalName == "id")?.Value is { } named ? bars.GetValueOrDefault(named) : null;
                if (ReadRule(rule, twin) is { } read)
                    list.Add(new ConditionalFormat(ranges, (int)(SheetSections.Number(rule, "priority") ?? 0), read) { Place = place });
            }
            return list.OrderBy(f => f.Priority).ToList();
        }
    }

    ConditionalRule? ReadRule(XElement rule, XElement? twin)
    {
        static XElement? Child(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        static T Named<T>(string[] names, string? name, T usual) where T : struct, Enum => Array.IndexOf(names, name) is >= 0 and var at ? (T)Enum.ToObject(typeof(T), at) : usual;
        static Threshold Read(XElement limit) => new(Named(ThresholdNames, (string?)limit.Attribute("type"), ThresholdKind.Number),
            (string?)limit.Attribute("val") ?? limit.Elements().FirstOrDefault(e => e.Name.LocalName == "f")?.Value, !SheetSections.Flag(limit, "gte", true));
        var kind = (string?)rule.Attribute("type") switch
        {
            "cellIs" => ConditionKind.Cell,
            "containsText" => ConditionKind.Contains,
            "notContainsText" => ConditionKind.NotContains,
            "beginsWith" => ConditionKind.BeginsWith,
            "endsWith" => ConditionKind.EndsWith,
            "timePeriod" => ConditionKind.Period,
            "containsBlanks" => ConditionKind.Blanks,
            "notContainsBlanks" => ConditionKind.NoBlanks,
            "containsErrors" => ConditionKind.Errors,
            "notContainsErrors" => ConditionKind.NoErrors,
            "top10" => ConditionKind.Top,
            "aboveAverage" => ConditionKind.Average,
            "duplicateValues" => ConditionKind.Duplicates,
            "uniqueValues" => ConditionKind.Uniques,
            "colorScale" => ConditionKind.ColorScale,
            "dataBar" => ConditionKind.DataBar,
            "iconSet" => ConditionKind.Icons,
            _ => ConditionKind.Formula,
        };
        // Programs that leave formulas empty mean the others.
        var formulas = rule.Elements().Where(e => e.Name.LocalName is "formula" or "f" && !string.IsNullOrWhiteSpace(e.Value)).Select(e => e.Value).ToList();
        var styles = Workbook.Styles;
        var look = SheetSections.Number(rule, "dxfId") is { } id && id >= 0 && id < styles.DifferentialFormats.Count ? Stylesheet.Changes(styles.DifferentialFormats[(int)id], styles)
            : Child(rule, "dxf") is { } own ? Stylesheet.Changes(styles.ReadDifferential(own), styles) : null;
        var made = new ConditionalRule
        {
            Kind = kind, Operator = Named(OperatorNames, (string?)rule.Attribute("operator"), ComparisonOperator.Between), First = kind is ConditionKind.Cell or ConditionKind.Formula ? formulas.FirstOrDefault() : null,
            Second = kind == ConditionKind.Cell && formulas.Count > 1 ? formulas[1] : null, Text = (string?)rule.Attribute("text") ?? (formulas.Count > 0 ? SoughtBy(kind, formulas[0]) : null), Period = Named(PeriodNames, (string?)rule.Attribute("timePeriod"), DatePeriod.Today),
            Rank = (int)(SheetSections.Number(rule, "rank") ?? 10), Percent = SheetSections.Flag(rule, "percent", false), Bottom = SheetSections.Flag(rule, "bottom", false),
            Below = !SheetSections.Flag(rule, "aboveAverage", true), OrEqual = SheetSections.Flag(rule, "equalAverage", false), Deviations = (int)(SheetSections.Number(rule, "stdDev") ?? 0),
            Look = look, StopIfTrue = SheetSections.Flag(rule, "stopIfTrue", false),
        };
        switch (kind)
        {
            case ConditionKind.ColorScale when Child(rule, "colorScale") is { } scale:
                var limits = scale.Elements().Where(e => e.Name.LocalName == "cfvo").Select(Read).ToList();
                var colors = scale.Elements().Where(e => e.Name.LocalName == "color").Select(e => Stylesheet.ReadColor(e) ?? default).ToList();
                return made with { Colors = limits.Zip(colors, (limit, color) => new ColorStop(limit, color)).ToList() };
            case ConditionKind.DataBar when Child(rule, "dataBar") is { } bar:
                var newer = Child(twin, "dataBar") ?? (bar.Name.NamespaceName == SheetSections.X14 ? bar : null);
                var ends = (newer ?? bar).Elements().Where(e => e.Name.LocalName == "cfvo").Select(Read).ToList();
                StyleColor? Of(string name) => Stylesheet.ReadColor(Child(newer, name));
                return made with
                {
                    Bar = new DataBarLook
                    {
                        Color = Stylesheet.ReadColor(Child(bar, "color") ?? Child(newer, "fillColor")) ?? default, Lowest = ends.Count > 0 ? ends[0] : Threshold.Lowest, Highest = ends.Count > 1 ? ends[1] : Threshold.Highest,
                        ShowValue = SheetSections.Flag(bar, "showValue", true), Gradient = SheetSections.Flag(newer, "gradient", true), Border = SheetSections.Flag(newer, "border", false) ? Of("borderColor") : null,
                        NegativeColor = newer == null || SheetSections.Flag(newer, "negativeBarColorSameAsPositive", false) ? null : Of("negativeFillColor"),
                        NegativeBorder = SheetSections.Flag(newer, "negativeBarBorderColorSameAsPositive", true) ? null : Of("negativeBorderColor"),
                        Axis = newer == null ? DataBarAxis.None : Named(AxisNames, (string?)newer.Attribute("axisPosition"), DataBarAxis.Automatic), AxisColor = Of("axisColor") ?? StyleColor.FromRgb(0),
                        Direction = Named(DirectionNames, (string?)newer?.Attribute("direction"), DataBarDirection.Context),
                        MinLength = (int)(SheetSections.Number(newer ?? bar, "minLength") ?? 10), MaxLength = (int)(SheetSections.Number(newer ?? bar, "maxLength") ?? 90),
                    },
                };
            case ConditionKind.Icons when Child(rule, "iconSet") is { } icons:
                return made with
                {
                    Icons = new IconSetLook
                    {
                        Set = (string?)icons.Attribute("iconSet") ?? "3TrafficLights1", Thresholds = icons.Elements().Where(e => e.Name.LocalName == "cfvo").Select(Read).Skip(1).ToList(),
                        Reverse = SheetSections.Flag(icons, "reverse", false), ShowValue = SheetSections.Flag(icons, "showValue", true),
                        Picks = icons.Elements().Where(e => e.Name.LocalName == "cfIcon").Select(e => (string?)e.Attribute("iconSet") is { } picked and not "NoIcons" ? new IconPick(picked, (int)(SheetSections.Number(e, "iconId") ?? 0) + 1) : IconPick.None).ToList(),
                    },
                };
            case ConditionKind.ColorScale or ConditionKind.DataBar or ConditionKind.Icons:
                return null;
        }
        return made;
    }
}
