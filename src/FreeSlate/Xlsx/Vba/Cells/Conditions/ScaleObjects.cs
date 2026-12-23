using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The values color scales, data bars and sets of icons go by, as macros give and read them.</summary>
static class Limits
{
    static readonly Choices<ThresholdKind> Kinds = new((ThresholdKind.Number, 0), (ThresholdKind.Lowest, 1), (ThresholdKind.Highest, 2), (ThresholdKind.Percent, 3), (ThresholdKind.Formula, 4),
        (ThresholdKind.Percentile, 5), (ThresholdKind.AutoLowest, 6), (ThresholdKind.AutoHighest, 7));

    /// <summary>The number Excel's constants have for a kind of value (XlConditionValueTypes).</summary>
    public static VbaValue Type(Threshold at) => Kinds.Of(at.Kind);

    /// <summary>The value: a number, 0 for the lowest and the highest one (measured), or a formula as the user reads it.</summary>
    public static VbaValue Value(ConditionObject rule, Threshold at) => at.Value is not { Length: > 0 } filed ? 0.0
        : RuleTexts.Number(filed) is { } number ? number : RuleTexts.Shown(rule.Sheet, filed, rule.First, rule.First);

    /// <summary>The same place with another kind of value.</summary>
    /// <exception cref="VbaException">Error 5: there is no such kind.</exception>
    public static Threshold Turned(Threshold at, VbaValue type)
    {
        if (!Kinds.TryGet(type, out var kind))
            throw ExcelErrors.Invalid();
        return at with { Kind = kind, Value = kind is ThresholdKind.Lowest or ThresholdKind.Highest or ThresholdKind.AutoLowest or ThresholdKind.AutoHighest ? null : at.Value ?? "0" };
    }

    /// <summary>The same place with another value: a number, or a formula in the user's language.</summary>
    /// <exception cref="VbaException">Error 1004: it is neither.</exception>
    public static Threshold Given(ConditionObject rule, Threshold at, VbaValue value)
    {
        // The lowest and the highest value are what they are.
        if (at.Kind is ThresholdKind.Lowest or ThresholdKind.Highest or ThresholdKind.AutoLowest or ThresholdKind.AutoHighest)
            return at;
        var filed = RuleTexts.Filed(rule.Sheet, value, rule.Book.Culture, rule.First, rule.First);
        return filed is null or ['"', ..] ? throw ExcelErrors.Failed() : at with { Value = filed };
    }
}

/// <summary>A color of a scale or a bar.</summary>
sealed class FormatColorObject(VbaObject owner, Workbook book, Func<StyleColor> get, Action<StyleColor> set) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<FormatColorObject>("FormatColor", t =>
    {
        t.Property("Color", o => o.Look.Number(o.Now) ?? 0, (o, value) => o.Now = LookTarget.ColorOf(value));
        t.Property("ColorIndex As XlColorIndex", o => LookTarget.IsAutomatic(o.Now) ? -4105 : o.Look.Nearest(o.Now), (o, value) =>
            o.Now = value.ToInt32() is -4105 or 0 ? StyleColor.Automatic : o.Look.FromPalette(value.ToInt32()));
        t.Property("ThemeColor", o => o.Now is { Kind: ColorKind.Theme } color ? color.Index + 1 : 0, (o, value) => o.Now = LookTarget.FromTheme(value));
        t.Property("TintAndShade", o => o.Now.Tint, (o, value) => o.Now = LookTarget.Shaded(o.Now, value));
        t.Inherits(Shared);
    });

    StyleColor Now { get => get(); set => set(value); }

    /// <summary>What knows the colors of the workbook.</summary>
    ChangeLook Look => new(Book, owner, static () => new FormatChange(), static _ => { });

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}

/// <summary>A rule that gives every value a color between those of two or three.</summary>
sealed class ColorScaleObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<ColorScaleObject>("ColorScale", t =>
    {
        DescribeRule(t, false);
        t.Get("ColorScaleCriteria As ColorScaleCriteria", o => new ColorScaleCriteriaObject(o));
        DescribeFormula(t);
        t.Inherits(Shared);
    });

    /// <summary>The colors of a new scale (measured).</summary>
    /// <exception cref="VbaException">Error 9: a scale has two or three.</exception>
    public static IReadOnlyList<ColorStop> Usual(int colors) => colors switch
    {
        2 => [new(Threshold.Lowest, StyleColor.FromRgb(0xFF7128)), new(Threshold.Highest, StyleColor.FromRgb(0xFFEF9C))],
        3 => [new(Threshold.Lowest, StyleColor.FromRgb(0xF8696B)), new(Threshold.Percentile(50), StyleColor.FromRgb(0xFFEB84)), new(Threshold.Highest, StyleColor.FromRgb(0x63BE7B))],
        _ => throw ExcelErrors.OutOfRange(),
    };

    /// <summary>The formula that says when a scale, a bar or a set of icons counts: it has no place in files, nor here.</summary>
    internal static void DescribeFormula<T>(VbaTypeBuilder<T> t) where T : ConditionObject => t.Property("Formula As String", o =>
    {
        _ = o.Now;
        return "";
    }, (_, value) =>
    {
        if (value.ToText().Length > 0)
            throw ExcelErrors.Failed();
    });

    public override VbaType Type => Described;
}

/// <summary>The colors of a scale.</summary>
sealed class ColorScaleCriteriaObject(ColorScaleObject rule) : SheetPart(rule.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ColorScaleCriteriaObject>("ColorScaleCriteria", t =>
    {
        t.Collection("ColorScaleCriterion", o => o.Rule.Rule.Colors.Count,
            (o, index) => index.ToInt32() is >= 1 and var place && place <= o.Rule.Rule.Colors.Count ? new ColorScaleCriterionObject(o.Rule, place - 1) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    ColorScaleObject Rule => rule;

    public override VbaType Type => Described;

    public override VbaObject? Parent => rule;
}

/// <summary>A color of a scale, and the value that has it.</summary>
sealed class ColorScaleCriterionObject(ColorScaleObject rule, int place) : SheetPart(rule.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ColorScaleCriterionObject>("ColorScaleCriterion", t =>
    {
        t.Get("Index As Long", o => o.Place + 1);
        t.Property("Type As XlConditionValueTypes", o => Limits.Type(o.Now.At), (o, value) => o.Now = o.Now with { At = Limits.Turned(o.Now.At, value) });
        t.Property("Value", o => Limits.Value(o.Rule, o.Now.At), (o, value) => o.Now = o.Now with { At = Limits.Given(o.Rule, o.Now.At, value) });
        t.Get("FormatColor As FormatColor", o => new FormatColorObject(o, o.Book, () => o.Now.Color, color => o.Now = o.Now with { Color = color }));
        t.Inherits(Shared);
    });

    ColorScaleObject Rule => rule;

    int Place => place;

    ColorStop Now
    {
        get => rule.Rule.Colors is var colors && place < colors.Count ? colors[place] : throw ExcelErrors.OutOfRange();
        set => rule.Rule = rule.Rule with { Colors = [.. rule.Rule.Colors.Select((stop, i) => i == place ? value : stop)] };
    }

    public override VbaType Type => Described;

    public override object Identity => (rule.Identity, place);

    public override VbaObject? Parent => rule;
}

/// <summary>A rule that puts a bar into each cell, as long as its value is high.</summary>
sealed class DatabarObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<DatabarObject>("Databar", t =>
    {
        DescribeRule(t, false);
        t.Get("MinPoint As ConditionValue", o => new ConditionValueObject(o, false));
        t.Get("MaxPoint As ConditionValue", o => new ConditionValueObject(o, true));
        t.Property("PercentMin As Long", o => o.Bar.MinLength, (o, value) => o.Bar = o.Bar with { MinLength = Length(value) });
        t.Property("PercentMax As Long", o => o.Bar.MaxLength, (o, value) => o.Bar = o.Bar with { MaxLength = Length(value) });
        t.Get("BarColor As Object", o => o.Color(o, bar => bar.Color, (bar, color) => bar with { Color = color }));
        t.Property("ShowValue As Boolean", o => o.Bar.ShowValue, (o, value) => o.Bar = o.Bar with { ShowValue = value.ToBoolean() });
        t.Property("Direction As Long", o => Directions.Of(o.Bar.Direction), (o, value) => o.Bar = o.Bar with { Direction = Directions.Get(value, "Direction", "Databar") });
        t.Property("BarFillType As XlDataBarFillType", o => o.Bar.Gradient ? 1 : 0, (o, value) => o.Bar = o.Bar with { Gradient = Either(value) });
        t.Property("AxisPosition As XlDataBarAxisPosition", o => (int)o.Bar.Axis, (o, value) => o.Bar = o.Bar with { Axis = value.ToInt32() is >= 0 and <= 2 and var axis ? (DataBarAxis)axis : throw ExcelErrors.Invalid() });
        t.Get("AxisColor As Object", o => o.Color(o, bar => bar.AxisColor, (bar, color) => bar with { AxisColor = color }));
        t.Get("BarBorder As DataBarBorder", o => new DataBarBorderObject(o));
        t.Get("NegativeBarFormat As NegativeBarFormat", o => new NegativeBarFormatObject(o));
        ColorScaleObject.DescribeFormula(t);
        t.Inherits(Shared);
    });

    static readonly Choices<DataBarDirection> Directions = new((DataBarDirection.Context, -5002), (DataBarDirection.LeftToRight, -5003), (DataBarDirection.RightToLeft, -5004));

    /// <summary>The bars a macro gives cells (measured): unlike those of the menu they have no axis, and negative values the color of the others.</summary>
    public static DataBarLook Usual => new()
    {
        Color = StyleColor.FromRgb(0x638EC6), Lowest = Threshold.Lowest, Highest = Threshold.Highest, NegativeColor = null, Axis = DataBarAxis.None,
    };

    /// <summary>The first of two choices, 0, or the second, 1.</summary>
    /// <exception cref="VbaException">Error 5: it is neither.</exception>
    internal static bool Either(VbaValue value) => value.ToInt32() switch { 0 => false, 1 => true, _ => throw ExcelErrors.Invalid() };

    static int Length(VbaValue value) => value.ToInt32() is >= 0 and <= 100 and var length ? length : throw ExcelErrors.Invalid();

    public DataBarLook Bar { get => Rule.Bar!; set => Rule = Rule with { Bar = value }; }

    /// <summary>A color of the bar as an object.</summary>
    internal FormatColorObject Color(VbaObject owner, Func<DataBarLook, StyleColor?> of, Func<DataBarLook, StyleColor, DataBarLook> with) =>
        new(owner, Book, () => of(Bar) ?? StyleColor.Automatic, color => Bar = with(Bar, color));

    public override VbaType Type => Described;
}

/// <summary>The value with the shortest bar, or with the longest.</summary>
sealed class ConditionValueObject(DatabarObject bar, bool highest) : SheetPart(bar.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ConditionValueObject>("ConditionValue", t =>
    {
        t.Get("Type As XlConditionValueTypes", o => Limits.Type(o.Now));
        t.Get("Value", o => Limits.Value(o.Bar, o.Now));
        t.Method("Modify(newtype As XlConditionValueTypes, [newvalue])", (o, a) =>
        {
            var at = Limits.Turned(o.Now, a[0]);
            o.Now = a.Has(1) ? Limits.Given(o.Bar, at, a[1]) : at;
        });
        t.Inherits(Shared);
    });

    DatabarObject Bar => bar;

    Threshold Now
    {
        get => highest ? bar.Bar.Highest : bar.Bar.Lowest;
        set => bar.Bar = highest ? bar.Bar with { Highest = value } : bar.Bar with { Lowest = value };
    }

    public override VbaType Type => Described;

    public override object Identity => (bar.Identity, highest);

    public override VbaObject? Parent => bar;
}

/// <summary>The line around the bars.</summary>
sealed class DataBarBorderObject(DatabarObject bar) : SheetPart(bar.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<DataBarBorderObject>("DataBarBorder", t =>
    {
        // A line begins with the color of the bars.
        t.Property("Type As XlDataBarBorderType", o => o.Bar.Bar.Border == null ? 0 : 1, (o, value) => o.Bar.Bar = o.Bar.Bar with { Border = DatabarObject.Either(value) ? o.Bar.Bar.Border ?? o.Bar.Bar.Color : null });
        t.Get("Color As Object", o => o.Bar.Color(o, bar => bar.Border, (bar, color) => bar with { Border = color }));
        t.Inherits(Shared);
    });

    DatabarObject Bar => bar;

    public override VbaType Type => Described;

    public override VbaObject? Parent => bar;
}

/// <summary>The bars of negative values.</summary>
sealed class NegativeBarFormatObject(DatabarObject bar) : SheetPart(bar.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<NegativeBarFormatObject>("NegativeBarFormat", t =>
    {
        t.Property("ColorType As XlDataBarNegativeColorType", o => o.Bar.Bar.NegativeColor == null ? 1 : 0,
            (o, value) => o.Bar.Bar = o.Bar.Bar with { NegativeColor = DatabarObject.Either(value) ? null : o.Bar.Bar.NegativeColor ?? StyleColor.FromRgb(0xFF0000) });
        t.Property("BorderColorType As XlDataBarNegativeColorType", o => o.Bar.Bar.NegativeBorder == null ? 1 : 0,
            (o, value) => o.Bar.Bar = o.Bar.Bar with { NegativeBorder = DatabarObject.Either(value) ? null : o.Bar.Bar.NegativeBorder ?? StyleColor.FromRgb(0xFF0000) });
        t.Get("Color As Object", o => o.Bar.Color(o, bar => bar.NegativeColor ?? bar.Color, (bar, color) => bar with { NegativeColor = color }));
        t.Get("BorderColor As Object", o => o.Bar.Color(o, bar => bar.NegativeBorder ?? bar.Border, (bar, color) => bar with { NegativeBorder = color }));
        t.Inherits(Shared);
    });

    DatabarObject Bar => bar;

    public override VbaType Type => Described;

    public override VbaObject? Parent => bar;
}

/// <summary>A rule that puts an icon into each cell, by where its value lies.</summary>
sealed class IconSetConditionObject(Worksheet sheet, Held<ConditionalFormat> handle) : ConditionObject(sheet, handle)
{
    public static readonly VbaType Described = VbaType.Of<IconSetConditionObject>("IconSetCondition", t =>
    {
        DescribeRule(t, false);
        t.Property("IconSet", o => o.Drawn.Picks.Count > 0 ? new IconSetObject(o.Book, "") : new IconSetObject(o.Book, o.Drawn.Set),
            (o, value) => o.Drawn = (value.AsObject is IconSetObject set ? Icons.Id(set.Name) : value.ToInt32()) is >= 1 and var id && id <= Icons.Count
                ? new IconSetLook { Set = Icons.Name(id), Reverse = o.Drawn.Reverse, ShowValue = o.Drawn.ShowValue } : throw ExcelErrors.Mismatch());
        t.Property("ReverseOrder As Boolean", o => o.Drawn.Reverse, (o, value) => o.Turn(value.ToBoolean()));
        t.Property("ShowIconOnly As Boolean", o => !o.Drawn.ShowValue, (o, value) => o.Drawn = o.Drawn with { ShowValue = !value.ToBoolean() });
        t.Property("PercentileValues As Boolean", o => o.Limits().Skip(1).All(at => at.Kind == ThresholdKind.Percentile), (o, value) =>
        {
            var kind = value.ToBoolean() ? ThresholdKind.Percentile : ThresholdKind.Percent;
            o.Drawn = o.Drawn with { Thresholds = [.. new IconSetLook { Set = o.Drawn.Set }.All().Skip(1).Select(at => at with { Kind = kind })] };
        });
        t.Get("IconCriteria As IconCriteria", o => new IconCriteriaObject(o));
        ColorScaleObject.DescribeFormula(t);
        t.Inherits(Shared);
    });

    public IconSetLook Drawn { get => Rule.Icons!; set => Rule = Rule with { Icons = value }; }

    /// <summary>The values from which the icons stand, of all of them.</summary>
    public List<Threshold> Limits() => [.. Drawn.All()];

    /// <summary>The icons as they are shown, the lowest values' first.</summary>
    public IReadOnlyList<IconPick> Shown()
    {
        var icons = Drawn;
        if (icons.Picks.Count > 0)
            return icons.Picks;
        return [.. Enumerable.Range(1, icons.Count).Select(i => new IconPick(icons.Set, icons.Reverse ? icons.Count + 1 - i : i))];
    }

    /// <summary>Turns the order of the icons round: those picked one by one are put the other way round, since a file cannot say both.</summary>
    void Turn(bool reverse)
    {
        var icons = Drawn;
        if (icons.Picks.Count > 0)
            Drawn = reverse ? icons with { Picks = [.. icons.Picks.Reverse()] } : icons;
        else
            Drawn = icons with { Reverse = reverse };
    }

    public override VbaType Type => Described;
}

/// <summary>The icons of a rule.</summary>
sealed class IconCriteriaObject(IconSetConditionObject rule) : SheetPart(rule.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<IconCriteriaObject>("IconCriteria", t =>
    {
        t.Collection("IconCriterion", o => o.Rule.Drawn.Count, (o, index) => index.ToInt32() is >= 1 and var place && place <= o.Rule.Drawn.Count ? new IconCriterionObject(o.Rule, place - 1) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    IconSetConditionObject Rule => rule;

    public override VbaType Type => Described;

    public override VbaObject? Parent => rule;
}

/// <summary>An icon of a rule, and the value from which it stands: the first one stands for all below the second.</summary>
sealed class IconCriterionObject(IconSetConditionObject rule, int place) : SheetPart(rule.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<IconCriterionObject>("IconCriterion", t =>
    {
        t.Get("Index As Long", o => o.Place + 1);
        t.Property("Type As XlConditionValueTypes", o => Limits.Type(o.Now), (o, value) => o.Now = Limits.Turned(o.Now, value));
        t.Property("Value", o => Limits.Value(o.Rule, o.Now), (o, value) => o.Now = Limits.Given(o.Rule, o.Now, value));
        t.Property("Operator As Long", o => o.Now.Above ? 5 : 7, (o, value) => o.Now = o.Now with { Above = value.ToInt32() switch { 5 => true, 7 => false, _ => throw ExcelErrors.Invalid() } });
        t.Property("Icon As XlIcon", o => o.Rule.Shown()[o.Place] is { Set: { } set } pick ? Icons.Number(set, pick.Icon) : -1, (o, value) =>
        {
            var pick = value.ToInt32() is var number && number == -1 ? IconPick.None : Icons.Find(number) is var (set, icon) ? new IconPick(set, icon) : throw ExcelErrors.Invalid();
            o.Rule.Drawn = o.Rule.Drawn with { Picks = [.. o.Rule.Shown().Select((shown, i) => i == o.Place ? pick : shown)], Reverse = false };
        });
        t.Inherits(Shared);
    });

    IconSetConditionObject Rule => rule;

    int Place => place;

    Threshold Now
    {
        get => rule.Limits() is var all && place < all.Count ? all[place] : throw ExcelErrors.OutOfRange();
        set
        {
            // All below the second icon have the first.
            if (place == 0)
                throw ExcelErrors.Failed();
            rule.Drawn = rule.Drawn with { Thresholds = [.. rule.Limits().Skip(1).Select((at, i) => i == place - 1 ? value : at)] };
        }
    }

    public override VbaType Type => Described;

    public override object Identity => (rule.Identity, place);

    public override VbaObject? Parent => rule;
}
