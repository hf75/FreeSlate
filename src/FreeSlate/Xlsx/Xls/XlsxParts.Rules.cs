using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The conditional formats of a sheet as Excel converts them from a .xls file (measured): a rule of a CF record with
/// the template a CFEx record names becomes the kind of rule the template made, a rule of a CF12 record a color scale,
/// data bar, top N or icon set; data bars carry the extension of Excel 2010 that Excel adds to them.
/// </summary>
sealed partial class XlsxParts
{
    static readonly string[] TimePeriods =
        ["today", "tomorrow", "yesterday", "last7Days", "lastMonth", "nextMonth", "thisWeek", "nextWeek", "lastWeek", "thisMonth"];

    static readonly string[] IconSets =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows",
        "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters",
    ];

    static readonly string[] ValueTypes = ["", "num", "min", "max", "percent", "percentile", "", "formula"];

    static readonly string[] TextOperators = ["containsText", "notContains", "beginsWith", "endsWith"];
    static readonly string[] TextTypes = ["containsText", "notContainsText", "beginsWith", "endsWith"];

    const string BarExtension = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
    const string RulesExtension = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
    const string Main2009 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /// <summary>
    /// Whether a rule is one Excel keeps only in the extension of Excel 2010 (measured: begins with, ends with); one of
    /// those from a CF12 record Excel drops.
    /// </summary>
    static bool Extended(XlsRule rule) => rule.Type is 1 or 2 && rule.Template == 8 && Parameter(rule) is 2 or 3;

    /// <summary>The kind of rule the file's kind and template make, and whether its formulas are written.</summary>
    static (string Type, bool Formulas) Kind(XlsRule rule) => rule.Type switch
    {
        3 => ("colorScale", false),
        4 => ("dataBar", false),
        5 => ("top10", false),
        6 => ("iconSet", false),
        _ => rule.Template switch
        {
            5 => ("top10", false),
            7 => ("uniqueValues", false),
            8 => (TextTypes[Math.Min(Parameter(rule), 3)], true),
            9 => ("containsBlanks", true),
            10 => ("notContainsBlanks", true),
            11 => ("containsErrors", true),
            12 => ("notContainsErrors", true),
            >= 15 and <= 24 => ("timePeriod", true),
            25 or 26 or 29 or 30 => ("aboveAverage", false),
            27 => ("duplicateValues", false),
            _ => (rule.Type == 1 ? "cellIs" : "expression", true),
        },
    };

    /// <summary>The first two bytes of a rule's template parameters: the kind of a text rule, the deviations of an average rule.</summary>
    static int Parameter(XlsRule rule) => rule.TemplateParams is { Length: >= 2 } bytes ? bytes[0] | bytes[1] << 8 : 0;

    /// <summary>A cfRule element; null where a formula cannot be read. A data bar gets the id of its extension.</summary>
    string? Rule(XlsRule rule, int sheet, int originRow, int originColumn, int priority, string? barId)
    {
        var (type, formulas) = Kind(rule);
        var markup = new StringBuilder("<cfRule type=\"").Append(type).Append('"');
        if (type is not ("colorScale" or "dataBar" or "iconSet") && rule.Dxf is { } formats)
        {
            // A rule that sets no format names none (measured).
            var dxf = Dxfn.Markup(formats, styles, colors: rule.DxfColors, gradient: rule.DxfGradient, scheme: rule.DxfScheme);
            if (dxf != "<dxf></dxf>")
                markup.Append(" dxfId=\"").Append(styles.Dxf(dxf)).Append('"');
        }
        markup.Append(" priority=\"").Append(priority).Append('"');
        if (rule.StopIfTrue)
            markup.Append(" stopIfTrue=\"1\"");
        string? text = null;
        if (formulas)
        {
            foreach (var formula in new[] { rule.Formula1, type == "cellIs" ? rule.Formula2 : null })
            {
                if (formula == null)
                    continue;
                var written = decoder.Text(formula, FormulaPlace.Range, sheet, originRow, originColumn, local: true);
                if (written == null)
                    return null;
                text += "<formula>" + XmlOut.Escape(written, attribute: false) + "</formula>";
            }
        }
        switch (type)
        {
            case "aboveAverage":
                if (rule.Template is 26 or 30)
                    markup.Append(" aboveAverage=\"0\"");
                if (Parameter(rule) is > 0 and var deviations)
                    markup.Append(" stdDev=\"").Append(deviations).Append('"');
                if (rule.Template is 29 or 30)
                    markup.Append(" equalAverage=\"1\"");
                break;
            case "top10":
                {
                    var (top, percent, rank) = rule.Type == 5 ? (rule.Top, rule.Percent, rule.Rank)
                        : rule.TemplateParams is { Length: >= 3 } bytes ? ((bytes[0] & 1) != 0, (bytes[0] & 2) != 0, bytes[1] | bytes[2] << 8)
                        : (true, false, 10);
                    if (percent)
                        markup.Append(" percent=\"1\"");
                    if (!top)
                        markup.Append(" bottom=\"1\"");
                    markup.Append(" rank=\"").Append(rank).Append('"');
                    break;
                }
            case "cellIs":
                if (rule.Operator is > 0 and < 9)
                    markup.Append(" operator=\"").Append(CompareOperators[rule.Operator]).Append('"');
                break;
            case "containsText" or "notContainsText" or "beginsWith" or "endsWith":
                markup.Append(" operator=\"").Append(TextOperators[Math.Min(Parameter(rule), 3)]).Append('"');
                // The text is the one the formula looks for (measured: Excel takes it from there).
                if (rule.Formula1 != null && decoder.Text(rule.Formula1, FormulaPlace.Range, sheet, originRow, originColumn, local: true) is { } formulaText
                    && FirstString(formulaText) is { } searched)
                    markup.Append(" text=\"").Append(XmlOut.Escape(searched, attribute: true)).Append('"');
                break;
            case "timePeriod":
                markup.Append(" timePeriod=\"").Append(TimePeriods[rule.Template - 15]).Append('"');
                break;
        }
        var inner = new StringBuilder(text);
        switch (type)
        {
            case "colorScale":
                inner.Append("<colorScale>");
                foreach (var value in rule.Values)
                {
                    if (Cfvo(value, sheet, originRow, originColumn) is not { } cfvo)
                        return null;
                    inner.Append(cfvo);
                }
                foreach (var color in rule.Colors)
                    XlsxStyles.Color(inner, "color", color);
                inner.Append("</colorScale>");
                break;
            case "dataBar":
                inner.Append("<dataBar");
                if ((rule.Flags & 2) != 0)
                    inner.Append(" showValue=\"0\"");
                inner.Append('>');
                foreach (var value in rule.Values)
                {
                    if (Cfvo(value, sheet, originRow, originColumn) is not { } cfvo)
                        return null;
                    inner.Append(cfvo);
                }
                foreach (var color in rule.Colors)
                    XlsxStyles.Color(inner, "color", color);
                inner.Append("</dataBar>");
                if (barId != null)
                    inner.Append("<extLst><ext uri=\"").Append(BarExtension).Append("\" xmlns:x14=\"").Append(Main2009).Append("\"><x14:id>")
                        .Append(barId).Append("</x14:id></ext></extLst>");
                break;
            case "iconSet":
                inner.Append("<iconSet");
                if (rule.IconSet != 3)
                    inner.Append(" iconSet=\"").Append(rule.IconSet < IconSets.Length ? IconSets[rule.IconSet] : IconSets[3]).Append('"');
                if ((rule.Flags & 1) != 0)
                    inner.Append(" showValue=\"0\"");
                if ((rule.Flags & 4) != 0)
                    inner.Append(" reverse=\"1\"");
                inner.Append('>');
                foreach (var value in rule.Values)
                {
                    if (Cfvo(value, sheet, originRow, originColumn) is not { } cfvo)
                        return null;
                    inner.Append(value.Equal ? cfvo : cfvo.Replace("/>", " gte=\"0\"/>", StringComparison.Ordinal));
                }
                inner.Append("</iconSet>");
                break;
        }
        return inner.Length == 0 ? markup.Append("/>").ToString() : markup.Append('>').Append(inner).Append("</cfRule>").ToString();
    }

    /// <summary>A value object as the cfvo element; null where its formula cannot be read.</summary>
    string? Cfvo(XlsCfvo value, int sheet, int originRow, int originColumn)
    {
        var type = value.Type < ValueTypes.Length && ValueTypes[value.Type].Length > 0 ? ValueTypes[value.Type] : "num";
        var markup = new StringBuilder("<cfvo type=\"");
        if (value.Formula != null)
        {
            var text = decoder.Text(value.Formula, FormulaPlace.Range, sheet, originRow, originColumn, local: true);
            if (text == null)
                return null;
            markup.Append(type is "min" or "max" ? "formula" : type).Append("\" val=\"").Append(XmlOut.Escape(text, attribute: true)).Append('"');
        }
        else
        {
            markup.Append(type).Append('"');
            if (value.Value is { } number)
                markup.Append(" val=\"").Append(number.ToString("R", CultureInfo.InvariantCulture)).Append('"');
        }
        return markup.Append("/>").ToString();
    }

    /// <summary>
    /// A rule of the extension of Excel 2010 that begins or ends with a text: its formula as the file gives it, its
    /// format in place, no text of its own (measured); null where the formula cannot be read.
    /// </summary>
    string? ExtendedRule(XlsRule rule, int sheet, int originRow, int originColumn, int priority, string id)
    {
        if (rule.Formula1 == null || decoder.Text(rule.Formula1, FormulaPlace.Range, sheet, originRow, originColumn, local: true) is not { } formula)
            return null;
        var type = TextTypes[Parameter(rule)];
        var markup = new StringBuilder("<x14:cfRule type=\"").Append(type).Append("\" priority=\"").Append(priority).Append('"');
        if (rule.StopIfTrue)
            markup.Append(" stopIfTrue=\"1\"");
        markup.Append(" operator=\"").Append(TextOperators[Parameter(rule)]).Append("\" id=\"").Append(id).Append("\"><xm:f>")
            .Append(XmlOut.Escape(formula, attribute: false)).Append("</xm:f>");
        if (rule.Dxf is { } formats)
        {
            var dxf = Dxfn.Markup(formats, styles, colors: rule.DxfColors, gradient: rule.DxfGradient, scheme: rule.DxfScheme);
            if (dxf != "<dxf></dxf>")
                markup.Append("<x14:dxf>").Append(dxf, 5, dxf.Length - 11).Append("</x14:dxf>");
        }
        return markup.Append("</x14:cfRule>").ToString();
    }

    /// <summary>The value object of a data bar in the extension of Excel 2010: its kind, its value as a formula.</summary>
    string? BarCfvo(XlsCfvo value, int sheet, int originRow, int originColumn)
    {
        var type = value.Type < ValueTypes.Length && ValueTypes[value.Type].Length > 0 ? ValueTypes[value.Type] : "num";
        string? formula = null;
        if (value.Formula != null)
        {
            formula = decoder.Text(value.Formula, FormulaPlace.Range, sheet, originRow, originColumn, local: true);
            if (formula == null)
                return null;
            if (type is "min" or "max")
                type = "formula";
        }
        else if (value.Value is { } number)
            formula = number.ToString("R", CultureInfo.InvariantCulture);
        return formula == null
            ? "<x14:cfvo type=\"" + type + "\"/>"
            : "<x14:cfvo type=\"" + type + "\"><xm:f>" + XmlOut.Escape(formula, attribute: false) + "</xm:f></x14:cfvo>";
    }

    /// <summary>The first text in quotes of a formula, its doubled quotes made single; null where it has none.</summary>
    static string? FirstString(string formula)
    {
        var start = formula.IndexOf('"', StringComparison.Ordinal);
        if (start < 0)
            return null;
        var text = new StringBuilder();
        for (var i = start + 1; i < formula.Length; i++)
        {
            if (formula[i] != '"')
            {
                text.Append(formula[i]);
                continue;
            }
            if (i + 1 < formula.Length && formula[i + 1] == '"')
            {
                text.Append('"');
                i++;
                continue;
            }
            return text.ToString();
        }
        return null;
    }

    sealed partial class XlsxSheet
    {
        /// <summary>The conditional formats of the sheet's extension of Excel 2010, each with its rules and cells.</summary>
        readonly StringBuilder extended = new();

        /// <summary>How many rules the extension holds, for their ids.</summary>
        int extendedCount;

        void ConditionalFormats(XmlOut markup)
        {
            var priority = 0;
            foreach (var format in sheet.ConditionalFormats)
            {
                if (format.Ranges.Count == 0 || format.Rules.Count == 0)
                    continue;
                var sqref = string.Join(" ", format.Ranges.Select(r => Range(r.Row1, r.Column1, r.Row2, r.Column2)));
                // Relative references count from the first cell of the cells' bounds (measured).
                var (originRow, originColumn) = (format.Ranges.Min(r => r.Row1), format.Ranges.Min(r => r.Column1));
                var rules = new StringBuilder();
                var more = new StringBuilder();
                foreach (var rule in format.Rules)
                {
                    ++priority;
                    var place = rule.Priority > 0 ? rule.Priority : priority;
                    if (Extended(rule))
                    {
                        if (!rule.Twelve && owner.ExtendedRule(rule, index, originRow, originColumn, place, NextId()) is { } extendedRule)
                            more.Append(extendedRule);
                        continue;
                    }
                    string? id = null;
                    string? bar = null;
                    if (rule.Type == 4 && rule.Values.Count == 2)
                    {
                        id = NextId();
                        bar = Bar(rule, id, originRow, originColumn);
                        if (bar == null)
                            id = null;
                    }
                    var written = owner.Rule(rule, index, originRow, originColumn, place, id);
                    if (written == null)
                        continue;
                    rules.Append(written);
                    if (bar != null)
                        more.Append(bar);
                }
                if (more.Length > 0)
                    extended.Append("<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">").Append(more)
                        .Append("<xm:sqref>").Append(sqref).Append("</xm:sqref></x14:conditionalFormatting>");
                if (rules.Length == 0)
                    continue;
                markup.Raw("<conditionalFormatting sqref=\"").Raw(sqref).Raw("\">").Raw(rules.ToString()).Raw("</conditionalFormatting>");
            }
        }

        /// <summary>An id of the extension's own making for a rule: Excel makes one at random.</summary>
        string NextId() => string.Create(CultureInfo.InvariantCulture, $"{{9F1D2C3B-0000-4000-8000-{index:X4}{extendedCount++:X8}}}");

        /// <summary>
        /// A data bar as Excel 2010 describes it, which Excel adds to the data bars of a .xls file (measured): from the
        /// shortest to the longest bar the file gives, of one color, without an axis; null where a value cannot be read.
        /// </summary>
        string? Bar(XlsRule rule, string id, int row, int column)
        {
            var values = new StringBuilder();
            foreach (var value in rule.Values)
            {
                if (owner.BarCfvo(value, index, row, column) is not { } cfvo)
                    return null;
                values.Append(cfvo);
            }
            var text = new StringBuilder("<x14:cfRule type=\"dataBar\" id=\"").Append(id).Append("\"><x14:dataBar");
            if (rule.Shortest != 10)
                text.Append(" minLength=\"").Append(rule.Shortest).Append('"');
            if (rule.Longest != 90)
                text.Append(" maxLength=\"").Append(rule.Longest).Append('"');
            return text.Append(" negativeBarColorSameAsPositive=\"1\" axisPosition=\"none\">").Append(values).Append("</x14:dataBar></x14:cfRule>").ToString();
        }

        /// <summary>The sheet's extensions: the conditional formats of Excel 2010.</summary>
        void Extensions(XmlOut markup)
        {
            if (extended.Length == 0)
                return;
            markup.Raw("<extLst><ext uri=\"").Raw(RulesExtension).Raw("\" xmlns:x14=\"").Raw(Main2009).Raw("\"><x14:conditionalFormattings>")
                .Raw(extended.ToString()).Raw("</x14:conditionalFormattings></ext></extLst>");
        }
    }
}
