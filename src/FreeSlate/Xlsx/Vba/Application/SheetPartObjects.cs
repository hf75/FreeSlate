using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The tab of a sheet: its color.</summary>
sealed class TabObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<TabObject>("Tab", t =>
    {
        // Without a color of its own Color is False and ColorIndex xlNone (measured).
        t.Property("Color", o => o.Sheet.TabColor is { } color ? Colors.Of(o.Book, color) : false, (o, value) =>
            o.Sheet.TabColor = value.Kind == VbaKind.Boolean ? null : Colors.From(value.ToInt32()));
        t.Property("ColorIndex As XlColorIndex", o => o.Sheet.TabColor is { } color ? Colors.Nearest(o.Book, Colors.Of(o.Book, color)) : Colors.None, (o, value) =>
            o.Sheet.TabColor = value.ToInt32() switch
            {
                Colors.None or Colors.Automatic => null,
                >= 1 and <= Colors.Count and var index => StyleColor.FromPalette(index + 7),
                _ => throw ExcelErrors.CannotSet("ColorIndex", "Tab"),
            });
        t.Property("ThemeColor As XlThemeColor", o => o.Sheet.TabColor is { Kind: ColorKind.Theme } color ? (int)color.Value + 1 : throw ExcelErrors.CannotGet("ThemeColor", "Tab"), (o, value) =>
            o.Sheet.TabColor = value.ToInt32() is >= 1 and <= 12 and var number ? StyleColor.FromTheme(number - 1) : throw ExcelErrors.CannotSet("ThemeColor", "Tab"));
        t.Property("TintAndShade", o => o.Sheet.TabColor?.Tint ?? 0.0, (o, value) =>
        {
            if (value.ToDouble() is not (>= -1 and <= 1 and var tint))
                throw ExcelErrors.CannotSet("TintAndShade", "Tab");
            if (o.Sheet.TabColor is { } color)
                o.Sheet.TabColor = color with { Tint = tint };
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>The groups of rows and columns of a sheet.</summary>
sealed class OutlineObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<OutlineObject>("Outline", t =>
    {
        t.Kept("AutomaticStyles As Boolean", false);
        t.Property("SummaryRow As XlSummaryRow", o => o.Sheet.SummaryBelow ? 1 : 0, (o, value) => o.Sheet.SummaryBelow = Side(value, "SummaryRow", 1, 0));
        t.Property("SummaryColumn As XlSummaryColumn", o => o.Sheet.SummaryRight ? -4152 : -4131, (o, value) => o.Sheet.SummaryRight = Side(value, "SummaryColumn", -4152, -4131));
        t.Method("ShowLevels([RowLevels], [ColumnLevels]) As Variant", (o, a) =>
        {
            if (!a.Has(0) && !a.Has(1))
                throw ExcelErrors.MethodFailed("ShowLevels", "Outline");
            o.Sheet.ShowOutlineLevels(Depth(a, 0), Depth(a, 1));
            return true;
        });
        t.Inherits(Shared);
    });

    /// <summary>How many levels are shown: 0 leaves them as they are, others than 0 to 8 are refused (measured).</summary>
    static int Depth(VbaArguments a, int index) => a.Whole(index, 0) is >= 0 and <= 8 and var depth ? depth : throw ExcelErrors.MethodFailed("ShowLevels", "Outline");

    static bool Side(VbaValue value, string property, int yes, int no) =>
        value.ToInt32() is var number && (number == yes || number == no) ? number == yes : throw ExcelErrors.CannotSet(property, "Outline");

    public override VbaType Type => Described;

    public override object KeptBy => (Sheet, "Outline");
}

/// <summary>What the protection of a sheet allows.</summary>
sealed class ProtectionObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ProtectionObject>("Protection", t =>
    {
        Allows("AllowFormattingCells", SheetAllowances.FormatCells);
        Allows("AllowFormattingColumns", SheetAllowances.FormatColumns);
        Allows("AllowFormattingRows", SheetAllowances.FormatRows);
        Allows("AllowInsertingColumns", SheetAllowances.InsertColumns);
        Allows("AllowInsertingRows", SheetAllowances.InsertRows);
        Allows("AllowInsertingHyperlinks", SheetAllowances.InsertHyperlinks);
        Allows("AllowDeletingColumns", SheetAllowances.DeleteColumns);
        Allows("AllowDeletingRows", SheetAllowances.DeleteRows);
        Allows("AllowSorting", SheetAllowances.Sort);
        Allows("AllowFiltering", SheetAllowances.AutoFilter);
        Allows("AllowUsingPivotTables", SheetAllowances.PivotTables);
        // Of a sheet that is not protected all is False.
        void Allows(string name, SheetAllowances allowance) => t.Get(name + " As Boolean", o => o.Sheet.IsProtected && o.Sheet.Allowances.HasFlag(allowance));
        t.Get("AllowEditRanges As AllowEditRanges", o => new AllowEditRangesObject(o.Sheet));
    });

    public override VbaType Type => Described;
}

/// <summary>What programs keep with a sheet: names and texts.</summary>
sealed class CustomPropertiesObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<CustomPropertiesObject>("CustomProperties", t =>
    {
        t.Collection("CustomProperty", o => o.Sheet.CustomProperties.Count, (o, index) => new CustomPropertyObject(o.Sheet, ArgumentReading.Place(index.ToInt32(), o.Sheet.CustomProperties.Count) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange()));
        t.Method("Add(Name As String, Value) As CustomProperty", (o, a) =>
        {
            o.Sheet.SetCustomProperties([.. o.Sheet.CustomProperties, new(a[0].ToText(), a[1].ToText())]);
            return new CustomPropertyObject(o.Sheet, o.Sheet.CustomProperties.Count - 1);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>One of them, by its place.</summary>
sealed class CustomPropertyObject(Worksheet sheet, int place) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<CustomPropertyObject>("CustomProperty", t =>
    {
        t.Property("Name As String", o => o.Own.Key, (o, value) => o.Own = new(value.ToText(), o.Own.Value));
        t.Property("Value", o => o.Own.Value, (o, value) => o.Own = new(o.Own.Key, value.ToText()));
        t.Get("_Default", o => o.Own.Value);
        t.Default("_Default");
        t.Method("Delete", o => o.Sheet.SetCustomProperties([.. o.Sheet.CustomProperties.Where((_, i) => i != o.At)]));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => new CustomPropertiesObject(Sheet);

    int At => place;

    KeyValuePair<string, string> Own
    {
        get => Sheet.CustomProperties is var all && place < all.Count ? all[place] : throw ExcelErrors.Deleted();
        set => Sheet.SetCustomProperties([.. Sheet.CustomProperties.Select((p, i) => i == place ? value : p)]);
    }
}
