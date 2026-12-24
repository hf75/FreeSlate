using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The rules of conditional formatting that hold for cells of a range, by the order they are looked at.</summary>
sealed class FormatConditionsObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<FormatConditionsObject>("FormatConditions", t =>
    {
        t.Collection("Object", o => o.Those.Count, (o, index) => o.Those is var rules && ArgumentReading.Place(index, rules.Count) is >= 0 and var place ? ConditionObject.Of(o.Sheet, rules[place], o.cells) : throw ExcelErrors.OutOfRange());
        t.Method("Add(Type As XlFormatConditionType, [Operator], [Formula1], [Formula2], [String], [TextOperator], [DateOperator], [ScopeType]) As Object",
            (o, a) => o.Add(FormatConditionObject.Made(o.Sheet, o.Areas, a, a[5], a[6])));
        t.Method("AddColorScale(ColorScaleType As Long) As Object", (o, a) => o.Add(new ConditionalRule { Kind = ConditionKind.ColorScale, Colors = ColorScaleObject.Usual(a[0].ToInt32()) }));
        t.Method("AddDatabar As Object", (o, _) => o.Add(ConditionalRule.DataBar(DatabarObject.Usual)));
        t.Method("AddIconSetCondition As Object", (o, _) => o.Add(ConditionalRule.IconSet("3TrafficLights1")));
        t.Method("AddTop10 As Object", (o, _) => o.Add(ConditionalRule.Top(10)));
        t.Method("AddAboveAverage As Object", (o, _) => o.Add(ConditionalRule.AboveAverage()));
        t.Method("AddUniqueValues As Object", (o, _) => o.Add(ConditionalRule.Uniques()));
        t.Method("Delete", o =>
        {
            foreach (var area in o.Areas)
                o.Sheet.ClearConditionalFormats(area);
        });
        t.Inherits(Shared);
    });

    readonly RangeObject cells = cells;

    IReadOnlyList<RangeRef> Areas => cells.Areas;

    /// <summary>The rules for one or more of the cells.</summary>
    List<Held<ConditionalFormat>> Those
    {
        get
        {
            var areas = Areas;
            return [.. Excel.RulesOf(Sheet).All.Where(rule => rule.Now!.Ranges.Any(r => areas.Any(r.Intersects)))];
        }
    }

    VbaValue Add(ConditionalRule rule)
    {
        ExcelApplication.CheckFreed(Sheet, SheetAllowances.FormatCells);
        return ConditionObject.Of(Sheet, Excel.RulesOf(Sheet).Add(Areas, rule), cells);
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, cells.Identity);

    public override VbaObject? Parent => cells;
}

/// <summary>A rule that compares, that asks a formula, for a text, a time, blanks or errors.</summary>
sealed class FormatConditionObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    /// <summary>How texts are asked for, by the numbers of XlContainsOperator.</summary>
    static readonly Dictionary<ConditionKind, int> Texts = new() { [ConditionKind.Contains] = 0, [ConditionKind.NotContains] = 1, [ConditionKind.BeginsWith] = 2, [ConditionKind.EndsWith] = 3 };

    static readonly Choices<DatePeriod> Periods = new((DatePeriod.Today, 0), (DatePeriod.Yesterday, 1), (DatePeriod.Last7Days, 2), (DatePeriod.ThisWeek, 3), (DatePeriod.LastWeek, 4), (DatePeriod.LastMonth, 5),
        (DatePeriod.Tomorrow, 6), (DatePeriod.NextWeek, 7), (DatePeriod.NextMonth, 8), (DatePeriod.ThisMonth, 9));

    public static readonly VbaType Described = VbaType.Of<FormatConditionObject>("FormatCondition", t =>
    {
        DescribeRule(t, true);
        t.Get("Operator As Long", o => o.Rule is { Kind: ConditionKind.Cell } rule ? (int)rule.Operator + 1 : throw ExcelErrors.Failed());
        t.Get("Formula1 As String", o => o.Rule is var rule && (rule.First ?? Worksheet.RuleFormula(rule, o.First.ToString())) is { } formula ? RuleTexts.Shown(o.Sheet, formula, o.First, o.First) : throw ExcelErrors.Failed());
        t.Get("Formula2 As String", o => o.Rule is { Second: { } formula, Kind: ConditionKind.Cell } rule && HasTwo(rule.Operator) ? RuleTexts.Shown(o.Sheet, formula, o.First, o.First) : throw ExcelErrors.Failed());
        // A text that a formula gives is none to a macro, and is not changed for one (measured).
        t.Property("Text As String", o => !Texts.ContainsKey(o.Rule.Kind) ? throw ExcelErrors.Failed() : o.Rule.Text is null or ['=', ..] ? "" : o.Rule.Text,
            (o, value) => o.Rule = Texts.ContainsKey(o.Rule.Kind) && o.Rule.Text is not ['=', ..] ? o.Rule with { Text = value.ToText() } : throw ExcelErrors.Failed());
        t.Property("TextOperator As XlContainsOperator", o => Texts.TryGetValue(o.Rule.Kind, out var number) ? number : throw ExcelErrors.Failed(),
            (o, value) => o.Rule = Texts.TryGetValue(o.Rule.Kind, out _) ? o.Rule with { Kind = Asking(value) } : throw ExcelErrors.Failed());
        t.Property("DateOperator As XlTimePeriods", o => o.Rule is { Kind: ConditionKind.Period } rule ? Periods.Of(rule.Period) : throw ExcelErrors.Invalid(),
            (o, value) => o.Rule = o.Rule is { Kind: ConditionKind.Period } rule ? rule with { Period = When(value) } : throw ExcelErrors.Invalid());
        t.Method("Modify(Type As XlFormatConditionType, [Operator], [Formula1], [Formula2], [String], [Operator2])", (o, a) => o.Modify(a, a[5]));
        t.Method("_Modify(Type As XlFormatConditionType, [Operator], [Formula1], [Formula2])", (o, a) => o.Modify(a, VbaValue.Missing));
        t.Hide("_Modify");
        t.Inherits(Shared);
    });

    static bool HasTwo(ComparisonOperator comparison) => comparison is ComparisonOperator.Between or ComparisonOperator.NotBetween;

    static ConditionKind Asking(VbaValue number) => number.ToInt32() switch
    {
        0 => ConditionKind.Contains, 1 => ConditionKind.NotContains, 2 => ConditionKind.BeginsWith, 3 => ConditionKind.EndsWith, _ => throw ExcelErrors.Invalid(),
    };

    static DatePeriod When(VbaValue number) => Periods.TryGet(number, out var period) ? period : throw ExcelErrors.Invalid();

    /// <summary>
    /// The rule the arguments of Add and Modify tell: a type, an operator, two formulas and a text in this order, and what the text and the time are asked by. Formulas are written in the user's
    /// language, and numbers and texts are taken too. Their relative references are meant from the first cell of the first area, wherever the active cell is (all measured).
    /// </summary>
    /// <exception cref="VbaException">Error 449: a formula or a time is missing; error 5: something is none of what it should be (both measured).</exception>
    public static ConditionalRule Made(Worksheet sheet, IReadOnlyList<RangeRef> cells, VbaArguments a, VbaValue asking, VbaValue when)
    {
        var (from, first) = (cells[0].First, RuleTexts.First(cells));
        switch (a[0].ToInt32())
        {
            case 1:
                var comparison = !a.Has(1) ? ComparisonOperator.Between : a[1].ToInt32() is >= 1 and <= 8 and var number ? (ComparisonOperator)(number - 1) : throw ExcelErrors.Invalid();
                return Checked(new ConditionalRule { Kind = ConditionKind.Cell, Operator = comparison, First = Bound(2), Second = HasTwo(comparison) ? Bound(3) : null, StopIfTrue = true });
            case 2:
                return Checked(new ConditionalRule { Kind = ConditionKind.Formula, First = Bound(2), StopIfTrue = true });
            case 3:
                return new ConditionalRule { Kind = ConditionKind.ColorScale, Colors = ColorScaleObject.Usual(3) };
            case 4:
                return ConditionalRule.DataBar(DatabarObject.Usual);
            case 5:
                return ConditionalRule.Top(10);
            case 6:
                return ConditionalRule.IconSet("3TrafficLights1");
            case 8:
                return ConditionalRule.Uniques();
            case 9:
                var text = a.Has(4) ? a[4].ToText() : throw new VbaException(449);
                return Checked(new ConditionalRule { Kind = asking.IsMissing ? ConditionKind.Contains : Asking(asking), Text = text.StartsWith('=') ? "=" + Read(text) : text, StopIfTrue = true });
            // Excel makes the same rule of the two numbers that stand for nothing (measured).
            case 10 or 14 or 15:
                return ConditionalRule.Blanks() with { StopIfTrue = true };
            case 11:
                return ConditionalRule.InPeriod(when.IsMissing ? throw new VbaException(449) : When(when)) with { StopIfTrue = true };
            case 12:
                return ConditionalRule.AboveAverage();
            case 13:
                return ConditionalRule.NoBlanks() with { StopIfTrue = true };
            case 16:
                return ConditionalRule.Errors() with { StopIfTrue = true };
            case 17:
                return ConditionalRule.NoErrors() with { StopIfTrue = true };
            default:
                throw ExcelErrors.Invalid();
        }

        string Bound(int place)
        {
            if (!a.Has(place))
                throw new VbaException(449);
            var given = a[place];
            if (given.AsObject is { } holder)
                given = holder.GetDefault();
            try
            {
                return given.IsText && given.ToText() is ['=', ..] formula ? Read(formula) : RuleTexts.Filed(sheet, given, sheet.Workbook.Culture, from, first) ?? "\"\"";
            }
            catch (VbaException e) when (e.Number == ExcelErrors.Failed().Number)
            {
                throw ExcelErrors.Invalid();
            }
        }

        string Read(string formula)
        {
            try
            {
                return sheet.FormulaFromLocal(formula, from, first)[1..];
            }
            catch (FormatException)
            {
                throw ExcelErrors.Invalid();
            }
        }

        static ConditionalRule Checked(ConditionalRule rule) => rule.Fault() == null ? rule : throw ExcelErrors.Invalid();
    }

    /// <summary>Makes another rule of it; its look, its cells and its place in the order stay.</summary>
    void Modify(VbaArguments a, VbaValue asking)
    {
        var now = Now;
        var made = Made(Sheet, now.Ranges, a, asking, asking);
        Rule = made with { Look = now.Rule.Look };
    }

    public override VbaType Type => Described;
}

/// <summary>A rule for the highest or the lowest values.</summary>
sealed class Top10Object(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<Top10Object>("Top10", t =>
    {
        DescribeRule(t, true);
        t.Property("TopBottom As XlTopBottom", o => o.Rule.Bottom ? 0 : 1, (o, value) => o.Rule = o.Rule with { Bottom = value.ToInt32() switch { 0 => true, 1 => false, _ => throw ExcelErrors.Invalid() } });
        t.Property("Rank As Long", o => o.Rule.Rank, (o, value) => o.Rule = o.Rule with { Rank = value.ToInt32() });
        t.Property("Percent As Boolean", o => o.Rule.Percent, (o, value) => o.Rule = o.Rule with { Percent = value.ToBoolean() });
        DescribeScope(t);
        t.Inherits(Shared);
    });

    /// <summary>What a rule for a pivot table counts among: all values for every other one.</summary>
    internal static void DescribeScope<T>(VbaTypeBuilder<T> t) where T : ConditionObject => t.Property("CalcFor As XlCalcFor", _ => 0, (_, value) =>
    {
        if (value.ToInt32() != 0)
            throw ExcelErrors.Invalid();
    });

    public override VbaType Type => Described;
}

/// <summary>A rule for values above or below the average.</summary>
sealed class AboveAverageObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<AboveAverageObject>("AboveAverage", t =>
    {
        DescribeRule(t, true);
        t.Property("AboveBelow As XlAboveBelow", o => o.Rule is var rule && rule.Deviations > 0 ? rule.Below ? 5 : 4 : (rule.Below ? 1 : 0) + (rule.OrEqual ? 2 : 0), (o, value) =>
        {
            var number = value.ToInt32();
            if (number is < 0 or > 5)
                throw ExcelErrors.Invalid();
            o.Rule = o.Rule with { Below = number is 1 or 3 or 5, OrEqual = number is 2 or 3, Deviations = number < 4 ? 0 : Math.Max(1, o.Rule.Deviations) };
        });
        t.Property("NumStdDev As Long", o => Math.Max(1, o.Rule.Deviations), (o, value) =>
        {
            var number = value.ToInt32() is >= 1 and <= 3 and var some ? some : throw ExcelErrors.Invalid();
            if (o.Rule.Deviations > 0)
                o.Rule = o.Rule with { Deviations = number };
        });
        Top10Object.DescribeScope(t);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>A rule for values that are there once, or several times.</summary>
sealed class UniqueValuesObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<UniqueValuesObject>("UniqueValues", t =>
    {
        DescribeRule(t, true);
        t.Property("DupeUnique As XlDupeUnique", o => o.Rule.Kind == ConditionKind.Duplicates ? 1 : 0,
            (o, value) => o.Rule = o.Rule with { Kind = value.ToInt32() switch { 0 => ConditionKind.Uniques, 1 => ConditionKind.Duplicates, _ => throw ExcelErrors.Invalid() } });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
