using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

// The workbook's own styles for tables and pivot tables, and the ones new tables get.
public sealed partial class Workbook
{
    /// <summary>
    /// Adds a style for tables or pivot tables to the workbook, without any format or as a copy of another one. Its parts get their formats by
    /// <see cref="TableStyle.Format"/>; tables have it by <see cref="Table.StyleName"/>, pivot tables by <see cref="Xlsx.Pivot.PivotTable.StyleName"/>.
    /// One that is no copy is offered for tables alone (<see cref="TableStyle.ForPivotTables"/>).
    /// </summary>
    /// <param name="name">The style's name, which no other style for tables, slicers or timelines has.</param>
    /// <param name="from">The style it begins as; one of Excel's own is <see cref="Stylesheet.TableStyle"/>("TableStyleMedium9").</param>
    /// <exception cref="InvalidOperationException">There is a style of the name already.</exception>
    public TableStyle AddTableStyle(string name, TableStyle? from = null) => Styles.AddTableStyle(name, from);

    /// <summary>
    /// Deletes one of the workbook's own styles. Tables and pivot tables that have it get the one new ones have, which is Excel's usual one again where it was this one
    /// (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, or none of the workbook's.</exception>
    public void DeleteTableStyle(TableStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        if (style.Builtin || style.Owner != Styles)
            throw new InvalidOperationException(style.Builtin ? $"{style.Name} is one of Excel's own styles, which stay." : $"The workbook has no table style {style.Name}.");
        Styles.RemoveTableStyle(style);
        foreach (var table in Tables.Where(t => string.Equals(t.StyleName, style.Name, StringComparison.OrdinalIgnoreCase)).ToList())
            table.Restyle(Styles.DefaultTableStyle ?? TableStyle.Usual);
        foreach (var table in sheets.SelectMany(s => s.PivotTables).Where(t => string.Equals(t.StyleName, style.Name, StringComparison.OrdinalIgnoreCase)).ToList())
            table.Restyle(Styles.DefaultPivotStyle ?? TableStyle.UsualPivot);
    }

    /// <summary>The name of the style new tables get; null for none. Those there are keep theirs.</summary>
    /// <exception cref="ArgumentException">There is no style of the name.</exception>
    public string? DefaultTableStyle
    {
        get => Named(Styles.DefaultTableStyle, TableStyle.Usual);
        set => Styles.SetDefaultTableStyle(Known(value), pivot: false);
    }

    /// <summary>The name of the style new pivot tables get; null for none. Those there are keep theirs.</summary>
    /// <exception cref="ArgumentException">There is no style of the name.</exception>
    public string? DefaultPivotStyle
    {
        get => Named(Styles.DefaultPivotStyle, TableStyle.UsualPivot);
        set => Styles.SetDefaultTableStyle(Known(value), pivot: true);
    }

    static string? Named(string? name, string usual) => name == null ? usual : name.Length == 0 ? null : name;

    string Known(string? name) => name is null or "" ? "" : Styles.TableStyle(name)?.Name ?? throw new ArgumentException($"The workbook has no table style {name}.", nameof(name));
}
