using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

// What the rules make of one thing a cell shows: its icon, its fill, its font's color, its text. Only the rules that have a
// say in it are looked at, those that stop the others among them.
sealed partial class SheetConditions
{
    /// <summary>
    /// The icon a cell shows, by which filters and sorts find it (measured, tests/corpus/xlsx/questions/filter/12-icons): that of
    /// the first icon set that holds for it, and none where its rule was told to show none there; null for none.
    /// </summary>
    public CellIcon? IconAt(int row, int column)
    {
        var value = sheet[row, column];
        foreach (var rule in Holding(row, column, value, static r => r.Kind == Kind.Icons))
            return Icon(rule, Amount(value));
        return null;
    }

    /// <summary>The fill the rules give a cell, that of a color scale among them; null where they give none.</summary>
    public CellFill? FillAt(int row, int column)
    {
        var value = sheet[row, column];
        if (ByOthers)
            return ScaleAt(row, column, value) ?? FormatOverlay.Solid(LookAt(row, column)?.Format?.Fill);
        foreach (var rule in Holding(row, column, value, static r => r.Kind == Kind.Scale || FormatOverlay.Solid(r.Format?.Fill) != null))
        {
            if (rule.Kind != Kind.Scale)
                return FormatOverlay.Solid(rule.Format!.Fill);
            if (Scaled(rule, Amount(value)) is { } color)
                return new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromRgb(color) };
        }
        return null;
    }

    /// <summary>The font color the rules give a cell; null where they give none.</summary>
    public StyleColor? InkAt(int row, int column)
    {
        if (ByOthers)
            return LookAt(row, column)?.Format?.FontColor;
        foreach (var rule in Holding(row, column, sheet[row, column], static r => r.Format?.FontColor != null))
            return rule.Format!.FontColor;
        return null;
    }

    /// <summary>
    /// What the rules make of the text a cell shows for a value: the number format of the first that holds and has one, and
    /// whether a data bar or icons stand in place of the number, whatever the rules before them gave.
    /// </summary>
    public (NumberFormat? Format, bool Hidden) TextAt(int row, int column, in CellValue value)
    {
        NumberFormat? format = null;
        if (ByOthers)
        {
            foreach (var _ in Holding(row, column, value, static r => r.Hides))
                return (null, true);
            return (LookAt(row, column)?.NumberFormat(sheet.Workbook), false);
        }
        foreach (var rule in Holding(row, column, value, static r => r.Hides || r.HasNumberFormat))
        {
            if (rule.Hides)
                return (null, true);
            format ??= rule.NumberFormat(sheet.Workbook);
        }
        return (format, false);
    }

    /// <summary>Whether a rule changes what a cell's text says.</summary>
    public bool ChangesTexts { get; private set; }

    /// <summary>The rules of a kind that hold for a cell, in their order, as far as none before them stops.</summary>
    IEnumerable<Rule> Holding(int row, int column, CellValue value, Func<Rule, bool> concerned)
    {
        foreach (var rule in rules)
        {
            var asked = concerned(rule);
            if (!asked && !rule.Stop || !rule.Covers(row, column) || !Holds(rule, row, column, value))
                continue;
            if (asked)
                yield return rule;
            if (rule.Stop)
                yield break;
        }
    }
}
