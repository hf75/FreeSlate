using System.Globalization;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

// What cells are held to (validations) and what makes them look otherwise (conditional formats).
sealed partial class OdsWriter
{
    /// <summary>The names of the validations of each sheet, in their order.</summary>
    readonly Dictionary<Worksheet, List<(IReadOnlyList<RangeRef> Ranges, string Name)>> validations = [];

    /// <summary>A formula of a rule in OpenFormula, for the cell the rule is written for.</summary>
    string? Rule(Worksheet sheet, string? formula, CellRef at) => string.IsNullOrWhiteSpace(formula) ? null : OdsFormulaWriter.Write(book, sheet, formula, at.Row, at.Column, ruled: true);

    /// <summary>What a rule says, counted from the cell it is written for: the same wherever it stands. For another sheet it is another.</summary>
    static string Counted(Worksheet sheet, CellRef at, params string?[] formulas) => (sheet.Origin is { } origin ? origin.Table.ToString(CultureInfo.InvariantCulture) : sheet.Name) + "|"
        + string.Join('|', formulas.Select(f => f is { Length: > 0 } && FormulaParser.TryParse(f, at.Row, at.Column) is { } parsed ? FormulaWriter.Write(parsed, at.Row, at.Column, true) : f));

    /// <summary>The cell the formulas of a rule over ranges are written for: the first of the block that holds them all.</summary>
    static CellRef Base(IReadOnlyList<RangeRef> ranges) => new(ranges.Min(r => r.Row), ranges.Min(r => r.Column));

    void Validations()
    {
        var begun = false;
        var count = 0;
        var named = new HashSet<string>(StringComparer.Ordinal);
        foreach (var sheet in book.Sheets.Where(s => s.HasCells))
        {
            var own = validations[sheet] = [];
            foreach (var (ranges, rule) in sheet.Validations)
            {
                if (ranges.Count == 0)
                    continue;
                var at = Base(ranges);
                var name = told != null ? OdsTold.Called("val", Counted(sheet, at, rule.First, rule.Second) + "|" + (rule with { First = null, Second = null })) : "val" + (++count).ToString(CultureInfo.InvariantCulture);
                own.Add((ranges, name));
                if (told != null && !named.Add(name))
                    continue;
                if (!begun)
                    body.Start("table:content-validations");
                begun = true;
                body.Start("table:content-validation").Attr("table:name", name).Attr("table:condition", Condition(sheet, rule, at) is { } condition ? "of:" + condition : null)
                    .Attr("table:allow-empty-cell", rule.IgnoreBlank ? "true" : "false").Attr("table:base-cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(at)));
                if (rule.Kind == ValidationKind.List)
                    body.Attr("table:display-list", rule.DropDown ? "unsorted" : "none");
                Message("table:help-message", rule.PromptTitle, rule.PromptMessage, rule.ShowPrompt, null);
                Message("table:error-message", rule.ErrorTitle, rule.ErrorMessage, rule.ShowError, rule.Style switch { ValidationStyle.Warning => "warning", ValidationStyle.Information => "information", _ => "stop" });
                body.End();
            }
        }
        if (begun)
            body.End();
    }

    void Message(string element, string? title, string? text, bool shown, string? kind)
    {
        body.Start(element).Attr("table:title", string.IsNullOrEmpty(title) ? null : Clean(title)).Attr("table:message-type", kind).Attr("table:display", shown ? "true" : "false");
        if (!string.IsNullOrEmpty(text))
            Paragraphs(body, text);
        body.End();
    }

    static void Paragraphs(Markup output, string text)
    {
        foreach (var line in text.ReplaceLineEndings("\n").Split('\n'))
        {
            output.Start("text:p");
            Characters(output, line);
            output.End();
        }
    }

    string? Condition(Worksheet sheet, DataValidation rule, CellRef at)
    {
        if (rule.Kind == ValidationKind.Any || Rule(sheet, rule.First, at) is not { } first)
            return null;
        switch (rule.Kind)
        {
            case ValidationKind.Custom:
                return $"is-true-formula({first})";
            case ValidationKind.List:
                return $"cell-content-is-in-list({(rule.Entries is { Count: > 0 } entries ? string.Join(';', entries.Select(DataValidation.Literal)) : first)})";
        }
        var two = rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween;
        var second = two ? Rule(sheet, rule.Second, at) : null;
        if (two && second == null)
            return null;
        if (rule.Kind == ValidationKind.TextLength)
        {
            return two ? $"cell-content-text-length-is-{(rule.Operator == ComparisonOperator.Between ? "" : "not-")}between({first},{second})"
                : $"cell-content-text-length(){Sign(rule.Operator)}{first}";
        }
        var kind = rule.Kind switch { ValidationKind.Whole => "whole-number", ValidationKind.Date => "date", ValidationKind.Time => "time", _ => "decimal-number" };
        return $"cell-content-is-{kind}() and {Compared(rule.Operator, first, second)}";
    }

    static string Compared(ComparisonOperator comparison, string first, string? second) => comparison switch
    {
        ComparisonOperator.Between => $"cell-content-is-between({first},{second})",
        ComparisonOperator.NotBetween => $"cell-content-is-not-between({first},{second})",
        _ => $"cell-content(){Sign(comparison)}{first}",
    };

    static string Sign(ComparisonOperator comparison) => comparison switch
    {
        ComparisonOperator.Equal => "=",
        ComparisonOperator.NotEqual => "!=",
        ComparisonOperator.GreaterThan => ">",
        ComparisonOperator.LessThan => "<",
        ComparisonOperator.GreaterThanOrEqual => ">=",
        _ => "<=",
    };

    // ---------------------------------------------------------------- conditional formats

    /// <summary>
    /// A rule as a map of a cell style, as Excel writes and reads it: a comparison, or the formula Excel looks at for
    /// the rule; null for the rules maps have no words for (color scales, bars, icons).
    /// </summary>
    /// <returns>The last tells rules apart: the same for the same rule wherever it stands.</returns>
    (string Condition, string Style, string? Base, string Print)? Map(Worksheet sheet, ConditionalFormat format)
    {
        var (rule, at) = (format.Rule, Base(format.Ranges));
        string? condition = null;
        if (rule.Kind == ConditionKind.Cell)
        {
            var two = rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween;
            if (Rule(sheet, rule.First, at) is { } first && (two ? Rule(sheet, rule.Second, at) : "") is { } second)
                condition = Compared(rule.Operator, first, second);
        }
        else if (Asked(rule, format.Ranges, at) is { } formula && Rule(sheet, formula, at) is { } written)
            condition = $"is-true-formula({written})";
        if (condition == null)
            return null;
        var look = styles.Look(rule.Look);
        var print = told == null ? "" : OdsTold.Called("", $"{rule.Kind}|{rule.Operator}|{look}|{(rule.Kind == ConditionKind.Cell ? Counted(sheet, at, rule.First, rule.Second) : Counted(sheet, at, Asked(rule, format.Ranges, at)))}");
        return ("of:" + condition, look, OdsFormulaWriter.Address(sheet, new RangeRef(at)), print);
    }

    /// <summary>The formula that holds where a rule does; null for rules without one.</summary>
    static string? Asked(ConditionalRule rule, IReadOnlyList<RangeRef> ranges, CellRef at)
    {
        var cell = at.ToString();
        // A text that begins with an equals sign is the formula that gives one.
        var (text, length) = rule.Text is ['=', _, ..] ? (rule.Text[1..], $"LEN({rule.Text[1..]})") : (DataValidation.Literal(rule.Text ?? ""), (rule.Text ?? "").Length.ToString(CultureInfo.InvariantCulture));
        string Fixed(RangeRef range)
        {
            string Corner(int r, int c) => "$" + CellRef.ColumnName(c) + "$" + (r + 1).ToString(CultureInfo.InvariantCulture);
            return range.IsSingleCell ? Corner(range.Row, range.Column) : Corner(range.Row, range.Column) + ":" + Corner(range.LastRow, range.LastColumn);
        }
        var all = ranges.Count == 1 ? Fixed(ranges[0]) : "(" + string.Join(",", ranges.Select(Fixed)) + ")";
        var times = string.Join("+", ranges.Select(r => $"COUNTIF({Fixed(r)},{cell})"));
        switch (rule.Kind)
        {
            case ConditionKind.Formula:
                return rule.First;
            case ConditionKind.Contains:
                return $"NOT(ISERROR(SEARCH({text},{cell})))";
            case ConditionKind.NotContains:
                return $"ISERROR(SEARCH({text},{cell}))";
            case ConditionKind.BeginsWith:
                return $"LEFT({cell},{length})={text}";
            case ConditionKind.EndsWith:
                return $"RIGHT({cell},{length})={text}";
            case ConditionKind.Period:
                return Worksheet.PeriodFormula(rule.Period, cell);
            case ConditionKind.Blanks:
                return $"LEN(TRIM({cell}))=0";
            case ConditionKind.NoBlanks:
                return $"LEN(TRIM({cell}))>0";
            case ConditionKind.Errors:
                return $"ISERROR({cell})";
            case ConditionKind.NoErrors:
                return $"NOT(ISERROR({cell}))";
            case ConditionKind.Duplicates:
                return $"AND({times}>1,NOT(ISBLANK({cell})))";
            case ConditionKind.Uniques:
                return $"AND({times}=1,NOT(ISBLANK({cell})))";
            case ConditionKind.Top:
                {
                    var (find, sign, most) = rule.Bottom ? ("SMALL", ">=", "MIN") : ("LARGE", "<=", "MAX");
                    var rank = rule.Rank.ToString(CultureInfo.InvariantCulture);
                    return rule.Percent ? $"IF(INT(COUNT({all})*{rank}%)>0,{find}({all},INT(COUNT({all})*{rank}%)),{most}({all})){sign}{cell}"
                        : $"{find}({all},MIN({rank},COUNT({all}))){sign}{cell}";
                }
            case ConditionKind.Average:
                {
                    var away = rule.Deviations > 0 ? $"{(rule.Below ? "-" : "+")}{rule.Deviations.ToString(CultureInfo.InvariantCulture)}*STDEVP({all})" : "";
                    return $"AND(ISNUMBER({cell}),{cell}{(rule.Below ? "<" : ">")}{(rule.OrEqual ? "=" : "")}AVERAGE({all}){away})";
                }
            default:
                return null;
        }
    }

    /// <summary>The conditional formats as LibreOffice has them, its scales, bars and icons among them; Excel passes over these.</summary>
    void Conditions(Worksheet sheet, IReadOnlyList<ConditionalFormat> formats)
    {
        if (formats.Count == 0)
            return;
        body.Start("calcext:conditional-formats");
        foreach (var group in formats.GroupBy(f => string.Join(" ", f.Ranges.Select(r => OdsFormulaWriter.Address(sheet, r)))))
        {
            body.Start("calcext:conditional-format").Attr("calcext:target-range-address", group.Key);
            var rules = group.ToList();
            for (var i = 0; i < rules.Count; i++)
            {
                // In LibreOffice the first condition that holds is the one that counts, in Excel all are joined that do not say they end it: a note of our own keeps that.
                var ends = rules[i].Rule.IsCondition && rules.Skip(i + 1).Any(r => r.Rule.IsCondition);
                Condition(sheet, rules[i], rules[i].Rule.StopIfTrue == ends ? null : ends ? "false" : "true");
            }
            body.End();
        }
        body.End();
    }

    void Condition(Worksheet sheet, ConditionalFormat format, string? stops)
    {
        var own = stops != null && told == null ? Docx.Wml.Own.NamespaceName : null;
        var (rule, at) = (format.Rule, Base(format.Ranges));
        switch (rule.Kind)
        {
            case ConditionKind.ColorScale:
                body.Start("calcext:color-scale");
                foreach (var stop in rule.Colors)
                    Limit("calcext:color-scale-entry", sheet, stop.At, at, true).Attr("calcext:color", Hex(book.Styles.Resolve(stop.Color) ?? 0xFFFFFF)).End();
                body.End();
                return;
            case ConditionKind.DataBar when rule.Bar is { } bar:
                {
                    var color = Hex(book.Styles.Resolve(bar.Color) ?? 0x638EC6);
                    body.Start("calcext:data-bar").Attr("calcext:gradient", bar.Gradient ? null : "false").Attr("calcext:min-length", bar.MinLength == 0 ? null : bar.MinLength.ToString(CultureInfo.InvariantCulture))
                        .Attr("calcext:max-length", bar.MaxLength).Attr("calcext:show-value", bar.ShowValue ? null : "false")
                        .Attr("calcext:negative-color", bar.NegativeColor is { } negative ? Hex(book.Styles.Resolve(negative) ?? 0xFF0000) : color).Attr("calcext:positive-color", color)
                        .Attr("calcext:axis-position", bar.Axis switch { DataBarAxis.Middle => "middle", DataBarAxis.None => "none", _ => null }).Attr("calcext:axis-color", Hex(book.Styles.Resolve(bar.AxisColor) ?? 0));
                    Limit("calcext:formatting-entry", sheet, bar.Lowest, at, true).End();
                    Limit("calcext:formatting-entry", sheet, bar.Highest, at, false).End();
                    body.End();
                    return;
                }
            case ConditionKind.Icons when rule.Icons is { } icons:
                {
                    // LibreOffice has no word for a set turned round: its icons are picked the other way round then.
                    var picks = icons.Picks.Count > 0 ? icons.Picks : icons.Reverse ? Enumerable.Range(0, icons.Count).Select(i => new IconPick(icons.Set, icons.Count - i)).ToList() : [];
                    body.Start("calcext:icon-set").Attr("calcext:icon-set-type", icons.Set).Attr("calcext:custom", picks.Count > 0 ? "true" : null);
                    foreach (var pick in picks)
                        body.Start("calcext:custom-iconset").Attr("calcext:custom-iconset-name", pick.Set ?? icons.Set).Attr("calcext:custom-iconset-index", Number(pick.Set == null ? -1 : pick.Icon - 1)).End();
                    // Whether the cells show their values it says at the first icon.
                    var shown = icons.ShowValue;
                    foreach (var limit in icons.All())
                    {
                        Limit("calcext:formatting-entry", sheet, limit, at, true).Attr("calcext:greater_equal", limit.Above ? "false" : null).Attr("calcext:show-value", shown ? null : "false").End();
                        shown = true;
                    }
                    body.End();
                    return;
                }
            case ConditionKind.Period:
                body.Start("calcext:date-is").Attr("xmlns:fs", own).Attr("fs:stop", stops).Attr("calcext:style", styles.Look(rule.Look)).Attr("calcext:date", rule.Period switch
                {
                    DatePeriod.Today => "today",
                    DatePeriod.Yesterday => "yesterday",
                    DatePeriod.Tomorrow => "tomorrow",
                    DatePeriod.Last7Days => "last-7-days",
                    DatePeriod.ThisWeek => "this-week",
                    DatePeriod.LastWeek => "last-week",
                    DatePeriod.NextWeek => "next-week",
                    DatePeriod.ThisMonth => "this-month",
                    DatePeriod.LastMonth => "last-month",
                    _ => "next-month",
                }).End();
                return;
        }
        var text = rule.Text is ['=', _, ..] ? Rule(sheet, rule.Text[1..], at) : DataValidation.Literal(rule.Text ?? "");
        var rank = rule.Rank.ToString(CultureInfo.InvariantCulture);
        var value = rule.Kind switch
        {
            ConditionKind.Cell when rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween => Rule(sheet, rule.First, at) is { } low && Rule(sheet, rule.Second, at) is { } high
                ? $"{(rule.Operator == ComparisonOperator.Between ? "" : "not-")}between({low},{high})" : null,
            ConditionKind.Cell => Rule(sheet, rule.First, at) is { } than ? Sign(rule.Operator) + than : null,
            ConditionKind.Contains or ConditionKind.NotContains or ConditionKind.BeginsWith or ConditionKind.EndsWith when text == null => null,
            ConditionKind.Contains => $"contains-text({text})",
            ConditionKind.NotContains => $"not-contains-text({text})",
            ConditionKind.BeginsWith => $"begins-with({text})",
            ConditionKind.EndsWith => $"ends-with({text})",
            ConditionKind.Errors => "is-error",
            ConditionKind.NoErrors => "is-no-error",
            ConditionKind.Duplicates => "duplicate",
            ConditionKind.Uniques => "unique",
            ConditionKind.Top => $"{(rule.Bottom ? "bottom" : "top")}-{(rule.Percent ? "percent" : "elements")}({rank})",
            ConditionKind.Average when rule.Deviations == 0 => $"{(rule.Below ? "below" : "above")}{(rule.OrEqual ? "-equal" : "")}-average",
            _ => Asked(rule, format.Ranges, at) is { } formula && Rule(sheet, formula, at) is { } written ? $"formula-is({written})" : null,
        };
        if (value != null)
        {
            body.Start("calcext:condition").Attr("xmlns:fs", own).Attr("fs:stop", stops).Attr("calcext:apply-style-name", styles.Look(rule.Look)).Attr("calcext:value", value)
                .Attr("calcext:base-cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(at))).End();
        }
    }

    /// <summary>Begins an entry with the value a scale, a bar or an icon begins at.</summary>
    Markup Limit(string element, Worksheet sheet, Threshold limit, CellRef at, bool lowest)
    {
        // A number may be given by a formula as well ($A$1).
        var reckoned = limit.Kind == ThresholdKind.Formula || limit.Kind == ThresholdKind.Number && limit.Value is { Length: > 0 } given && !double.TryParse(given, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
        return body.Start(element).Attr("calcext:value", reckoned ? "=" + (Rule(sheet, limit.Value, at) ?? "0") : limit.Value ?? "0")
            .Attr("calcext:type", limit.Kind switch
            {
                ThresholdKind.Lowest => "minimum",
                ThresholdKind.Highest => "maximum",
                ThresholdKind.AutoLowest => "auto-minimum",
                ThresholdKind.AutoHighest => "auto-maximum",
                ThresholdKind.Percent => "percent",
                ThresholdKind.Percentile => "percentile",
                _ => reckoned ? "formula" : "number",
            });
    }

    // ---------------------------------------------------------------- filters

    /// <summary>The ranges with filters: the tables by their names, a sheet's own filter without one (Excel makes a table of a range with a name).</summary>
    void DatabaseRanges()
    {
        var begun = false;
        for (var i = 0; i < book.Sheets.Count; i++)
        {
            var sheet = book.Sheets[i];
            if (!sheet.HasCells)
                continue;
            foreach (var table in sheet.Tables)
                Range(sheet, table.Range, table.Name, table.HeaderRows > 0, table.TotalsRows > 0, Sorting.Filtering.Markup(table), Sorting.KeptSort.Markup(table));
            var (own, filter) = (sheet.AutoFilterRange, sheet.AutoFilterRange != null ? Sorting.Filtering.Markup(sheet) : null);
            var sort = filter?.Elements().FirstOrDefault(e => e.Name.LocalName == "sortState");
            // The filter may be that of a range the file has a name for.
            foreach (var name in book.Names)
            {
                if (OfData(name) is not var (on, range) || on != sheet)
                    continue;
                Range(sheet, range, name.Name, true, false, range == own ? filter : null, range == own ? sort : null);
                if (range == own)
                    own = null;
            }
            if (own is { } filtered)
                Range(sheet, filtered, null, true, false, filter, sort);
        }
        if (begun)
            body.End();

        void Range(Worksheet sheet, RangeRef range, string? name, bool headed, bool footed, System.Xml.Linq.XElement? filter, System.Xml.Linq.XElement? sort)
        {
            if (!begun)
                body.Start("table:database-ranges");
            begun = true;
            body.Start("table:database-range").Attr("table:name", name).Attr("table:target-range-address", OdsFormulaWriter.Address(sheet, range))
                .Attr("table:display-filter-buttons", filter != null ? "true" : null).Attr("table:contains-header", headed ? null : "false")
                // LibreOffice's word for a row of totals.
                .Attr("calcext:contains-footer", footed ? "true" : null);
            if (filter != null)
                Filter(filter, sheet, range);
            if (sort != null)
                Sorted(Sorting.KeptSort.Read(book, sort), range);
            body.End();
        }
    }

    /// <summary>
    /// How a range was sorted last: its columns by the values they hold, as Excel says it (measured; it leaves out what was sorted by colors or icons, and gives the
    /// items of a list of one's own as the kind of the data).
    /// </summary>
    void Sorted(Sorting.KeptSort? sort, RangeRef range)
    {
        if (sort is not { Columns: false, Keys.Count: > 0 } || sort.Keys.Any(k => k.Field.On != SortOn.Values || k.Cells.Column < range.Column || k.Cells.Column > range.LastColumn))
            return;
        body.Start("table:sort").Attr("table:case-sensitive", sort.MatchCase ? "true" : null);
        foreach (var (cells, field) in sort.Keys)
        {
            body.Start("table:sort-by").Attr("table:field-number", Number(cells.Column - range.Column)).Attr("table:data-type", field.CustomOrder is { } order ? Clean(string.Join(',', order)) : null)
                .Attr("table:order", field.Descending ? "descending" : null).End();
        }
        body.End();
    }

    void Filter(System.Xml.Linq.XElement filter, Worksheet sheet, RangeRef range)
    {
        // Groups of dates Excel keeps in an extension.
        static System.Xml.Linq.XElement? Of(System.Xml.Linq.XElement column) => column.Elements().FirstOrDefault() is not { Name.LocalName: "extLst" } first ? column.Elements().FirstOrDefault()
            : first.Descendants().FirstOrDefault(e => e.Name.LocalName == "filters" && !e.Elements().Any(i => i.Attribute("key") != null));
        var columns = filter.Elements().Where(e => e.Name.LocalName == "filterColumn").Select(c => (Field: (string?)c.Attribute("colId"), Of: Of(c))).Where(c => c.Of != null).ToList();
        var conditions = new List<(string Field, List<(string Operator, string Value, List<string>? Items)> Alternatives, bool And)>();
        foreach (var (field, of) in columns)
        {
            var list = new List<(string, string, List<string>?)>();
            var and = false;
            switch (of!.Name.LocalName)
            {
                case "filters":
                    {
                        var values = of.Elements().Where(e => e.Name.LocalName == "filter").Select(e => (string?)e.Attribute("val") ?? "").ToList();
                        if (int.TryParse(field, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < range.Columns)
                            values.AddRange(Sorting.FilterColumns.Days(sheet, range, index, of).Except(values));
                        if (values.Count > 0)
                            list.Add(("=", values[0], values));
                        if ((string?)of.Attribute("blank") is "1" or "true")
                            list.Add(("empty", "", null));
                        break;
                    }
                case "customFilters":
                    and = (string?)of.Attribute("and") is "1" or "true";
                    foreach (var custom in of.Elements())
                        list.Add(Custom((string?)custom.Attribute("operator"), (string?)custom.Attribute("val") ?? ""));
                    break;
                case "top10":
                    {
                        var percent = (string?)of.Attribute("percent") is "1" or "true";
                        list.Add((((string?)of.Attribute("top") is "0" or "false" ? "bottom " : "top ") + (percent ? "percent" : "values"), (string?)of.Attribute("val") ?? "10", null));
                        break;
                    }
            }
            if (field != null && list.Count > 0)
                conditions.Add((field, list, and));
        }
        if (conditions.Count == 0)
            return;
        // A regular expression holds for LibreOffice only in a filter of nothing else: a text beside it becomes one too, and where that cannot be the expressions become words.
        if (conditions.Exists(c => c.Alternatives.Exists(a => a.Operator is "match" or "!match")))
        {
            static bool Alone((string Operator, string Value, List<string>? Items) a) => a.Operator is "match" or "!match" || a.Operator is "=" or "!=" && a.Items is not { Count: > 1 }
                && !double.TryParse(a.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
            var alone = conditions.TrueForAll(c => c.Alternatives.TrueForAll(Alone));
            foreach (var (_, alternatives, _) in conditions)
            {
                for (var i = 0; i < alternatives.Count; i++)
                {
                    var (sign, value, _) = alternatives[i];
                    if (alone && sign is "=" or "!=")
                        alternatives[i] = (sign == "=" ? "match" : "!match", OdsPatterns.Expression(OdsPatterns.Literal(value) + "*", out _)![..^2], null);
                    else if (!alone && sign is "match" or "!match" && OdsPatterns.Pattern(value, true) is { } pattern && OdsPatterns.Word(pattern, sign == "!match") is var (word, text))
                        alternatives[i] = (word, text, null);
                }
            }
        }
        body.Start("table:filter");
        // Several columns, or two conditions of one that both have to hold, are joined; two of which one suffices stand in an "or".
        var parts = conditions.Sum(c => c.And ? c.Alternatives.Count : 1);
        if (parts > 1)
            body.Start("table:filter-and");
        foreach (var (field, alternatives, and) in conditions)
        {
            var either = !and && alternatives.Count > 1;
            if (either)
                body.Start("table:filter-or");
            foreach (var (sign, value, items) in alternatives)
            {
                // LibreOffice reads the words for empty cells only where they compare numbers (measured).
                var number = sign is "empty" or "!empty" || double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _) && items is not { Count: > 1 };
                body.Start("table:filter-condition").Attr("table:field-number", field).Attr("table:value", Clean(value)).Attr("table:operator", sign).Attr("table:data-type", number ? "number" : null);
                if (items is { Count: > 1 })
                {
                    foreach (var item in items)
                        body.Start("table:filter-set-item").Attr("table:value", Clean(item)).End();
                }
                body.End();
            }
            if (either)
                body.End();
        }
        if (parts > 1)
            body.End();
        body.End();
    }

    /// <summary>
    /// A comparison of a filter in OpenDocument's words. A pattern becomes a regular expression, the only form Excel writes and reads and LibreOffice knows too;
    /// the standard's words for texts that begin with something, end with it or hold it are nothing to Excel and a comparison with the text itself to LibreOffice (measured with both).
    /// </summary>
    static (string Operator, string Value, List<string>? Items) Custom(string? comparison, string value)
    {
        var not = comparison == "notEqual";
        if (comparison is null or "equal" or "notEqual")
        {
            if (value is "" or " ")
                return (not ? "!empty" : "empty", "", null);
            if (OdsPatterns.Expression(value, out var plain) is { } expression)
                return (not ? "!match" : "match", expression, null);
            value = plain;
        }
        return (comparison switch { "notEqual" => "!=", "greaterThan" => ">", "greaterThanOrEqual" => ">=", "lessThan" => "<", "lessThanOrEqual" => "<=", _ => "=" }, value, null);
    }
}
