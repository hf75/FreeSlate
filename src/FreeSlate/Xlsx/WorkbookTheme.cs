namespace FreeSlate.Xlsx;

/// <summary>
/// The theme of a workbook as cells use it: twelve colors and two fonts, which every color and font that names the theme
/// follows. Given to <see cref="Workbook.Theme"/> it changes them all at once:
/// <c>book.Theme = book.Theme with { BodyFont = "Arial" }</c>.
/// </summary>
public sealed record WorkbookTheme
{
    public string Name { get; init; } = "";

    /// <summary>
    /// The colors as red, green and blue (0xRRGGBB) in the order cell formats number them
    /// (<see cref="Styles.StyleColor.FromTheme"/>): light 1, dark 1, light 2, dark 2, the six accents, hyperlink and
    /// followed hyperlink.
    /// </summary>
    public IReadOnlyList<uint> Colors { get; init; } = [];

    /// <summary>The font of headings and the font of all other text; null where the workbook has no theme.</summary>
    public string? HeadingFont { get; init; }

    /// <inheritdoc cref="HeadingFont"/>
    public string? BodyFont { get; init; }

    /// <summary>The theme with another color in one of the twelve places.</summary>
    public WorkbookTheme WithColor(int index, uint color)
    {
        ArgumentOutOfRangeException.ThrowIfGreaterThan((uint)index, 11u, nameof(index));
        var colors = Colors.ToArray();
        colors[index] = color & 0xFFFFFF;
        return this with { Colors = colors };
    }
}

/// <summary>The parts of a theme that also stand in files of their own (<see cref="Workbook.SaveThemeScheme"/>, <see cref="Workbook.ApplyThemeScheme"/>).</summary>
public enum ThemeScheme
{
    /// <summary>The twelve colors.</summary>
    Colors,

    /// <summary>The fonts of headings and of all else.</summary>
    Fonts,

    /// <summary>The fills, lines and effects shapes take from the theme.</summary>
    Effects,
}
