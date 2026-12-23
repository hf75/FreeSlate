using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A rule of conditional formatting: what all kinds of them have.</summary>
abstract class ConditionObject(Worksheet sheet, Held<ConditionalFormat> handle) : SheetPart(sheet)
{
    /// <summary>The numbers Excel's constants have for the kinds of rules (XlFormatConditionType).</summary>
    static readonly Dictionary<ConditionKind, int> Types = new()
    {
        [ConditionKind.Cell] = 1, [ConditionKind.Formula] = 2, [ConditionKind.ColorScale] = 3, [ConditionKind.DataBar] = 4, [ConditionKind.Top] = 5, [ConditionKind.Icons] = 6, [ConditionKind.Duplicates] = 8,
        [ConditionKind.Uniques] = 8, [ConditionKind.Contains] = 9, [ConditionKind.NotContains] = 9, [ConditionKind.BeginsWith] = 9, [ConditionKind.EndsWith] = 9, [ConditionKind.Blanks] = 10,
        [ConditionKind.Period] = 11, [ConditionKind.Average] = 12, [ConditionKind.NoBlanks] = 13, [ConditionKind.Errors] = 16, [ConditionKind.NoErrors] = 17,
    };

    /// <summary>The object for a rule, by its kind.</summary>
    public static ConditionObject Of(Worksheet sheet, Held<ConditionalFormat> rule) => rule.Now!.Rule.Kind switch
    {
        ConditionKind.ColorScale => new ColorScaleObject(sheet, rule),
        ConditionKind.DataBar => new DatabarObject(sheet, rule),
        ConditionKind.Icons => new IconSetConditionObject(sheet, rule),
        ConditionKind.Top => new Top10Object(sheet, rule),
        ConditionKind.Average => new AboveAverageObject(sheet, rule),
        ConditionKind.Duplicates or ConditionKind.Uniques => new UniqueValuesObject(sheet, rule),
        _ => new FormatConditionObject(sheet, rule),
    };

    /// <summary>The members of all rules.</summary>
    /// <param name="looks">Whether the kind gives cells a look, and may keep the rules behind it from being looked at.</param>
    protected static void DescribeRule<T>(VbaTypeBuilder<T> t, bool looks) where T : ConditionObject
    {
        t.Get("Type As Long", o => Types[o.Rule.Kind]);
        t.Property("Priority As Long", o => o.Now.Priority, (o, value) => o.Move(value.ToInt32()));
        t.Method("SetFirstPriority", o => o.Move(1));
        t.Method("SetLastPriority", o => o.Move(1 + o.Rules.All.Max(r => r.Now!.Priority)));
        t.Method("Delete", o =>
        {
            _ = o.Now;
            o.Rules.Remove(o.Handle);
        });
        t.Get("AppliesTo As Range", o => new RangeObject(o.Sheet, o.Now.Ranges));
        t.Method("ModifyAppliesToRange(Range As Range)", (o, a) =>
        {
            var cells = a.Range(0);
            if (cells.Sheet != o.Sheet)
                throw ExcelErrors.Failed();
            o.Rules.Give(o.Handle, string.Join(',', cells.Areas.Select(r => r.ToMarkup())));
        });
        // Rules of pivot tables have a scope there: no other rule has one.
        t.Get("PTCondition As Boolean", _ => false);
        t.Property("ScopeType As XlPivotConditionScope", _ => throw ExcelErrors.Invalid(), (_, _) => throw ExcelErrors.Invalid());
        if (!looks)
        {
            t.Get("StopIfTrue As Boolean", o => o.Rule.StopIfTrue);
            return;
        }
        t.Property("StopIfTrue As Boolean", o => o.Rule.StopIfTrue, (o, value) => o.Rule = o.Rule with { StopIfTrue = value.ToBoolean() });
        t.Get("Font As Font", o => new FontObject(o.Look));
        t.Get("Interior As Interior", o => new InteriorObject(o.Look));
        t.Get("Borders As Borders", o => new BordersObject(o.Look));
        // As the user writes and reads formats, not as Range.NumberFormat (measured).
        t.Property("NumberFormat", o => o.Rule.Look?.NumberFormat is { } code ? Formats.NumberFormat.ToLocal(code, o.Book.Culture) : VbaValue.Empty, (o, value) =>
        {
            var code = value.IsNull || value.IsEmpty ? "" : value.ToText();
            o.Rule = o.Rule with { Look = (o.Rule.Look ?? new FormatChange()) with { NumberFormat = code.Length == 0 ? null : Formats.NumberFormat.FromLocal(code, o.Book.Culture) } };
        });
    }

    protected Held<ConditionalFormat> Handle => handle;

    protected SheetRules Rules => Excel.RulesOf(Sheet);

    /// <summary>The rule as it stands now.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted.</exception>
    public ConditionalFormat Now => Rules.Of(handle) ?? throw ExcelErrors.Deleted();

    /// <summary>What the rule says; a rule Excel would not take raises an error.</summary>
    public ConditionalRule Rule
    {
        get => Now.Rule;
        set
        {
            if (value.Fault() != null)
                throw ExcelErrors.Invalid();
            Rules.Replace(handle, value);
        }
    }

    /// <summary>The first of the rule's cells, which its formulas are written for in the file.</summary>
    public CellRef First => RuleTexts.First(Now.Ranges);

    RuleLook Look => new(this);

    void Move(int priority)
    {
        _ = Now;
        if (priority < 1)
            throw ExcelErrors.Invalid();
        Rules.Move(handle, priority);
    }

    public override object Identity => handle;

    public override VbaObject? Parent => new RangeObject(Sheet, Now.Ranges);
}

/// <summary>The look a rule gives the cells it holds for: only what it says of it; the rest is Null to macros.</summary>
sealed class RuleLook(ConditionObject rule) : LookTarget(rule.Book, rule)
{
    FormatChange Now => rule.Rule.Look ?? new FormatChange();

    public override IEnumerable<Formatting> Looks => [new Formatting(Now)];

    public override bool HasEdges => false;

    public override void Change(Func<Formatting, FormatChange> change)
    {
        var now = Now;
        var made = change(new Formatting(now));
        // A rule changes neither the font nor its size (measured), and bold and italic only together.
        if (made.FontName != null || made.FontScheme != null || made.FontSize != null || made.VerticalAlign != null)
            throw new InvalidOperationException("A rule of conditional formatting does not change this.");
        if (made.Bold != null || made.Italic != null)
            made = made with { Bold = made.Bold ?? now.Bold ?? false, Italic = made.Italic ?? now.Italic ?? false };
        Put(CellPattern.Merge(now, made));
    }

    public override void Forget(string property)
    {
        var now = Now;
        var left = CellPattern.Without(now, property);
        if (left != now)
            Put(left);
    }

    void Put(FormatChange look) => rule.Rule = rule.Rule with { Look = look };
}
