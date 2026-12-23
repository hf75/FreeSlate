using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

// Which parts of a format the named styles include.
public sealed partial class Workbook
{
    /// <summary>
    /// Says whether a named style gives cells a part of its format, as the boxes beside the parts in Excel's dialog of a style do. A style that does not
    /// include the number format leaves the cells it is given to theirs.
    /// </summary>
    /// <param name="name">The style, one of the workbook's or of Excel's own.</param>
    /// <param name="part">One part or several.</param>
    /// <param name="included">Whether it includes them.</param>
    public void IncludeInStyle(string name, FormatParts part, bool included = true)
    {
        ArgumentNullException.ThrowIfNull(name);
        var style = Styles.EnsureNamedStyle(name, Culture) ?? throw new ArgumentException($"The workbook has no style {name}.", nameof(name));
        foreach (var one in Enum.GetValues<FormatParts>())
        {
            if (one is not (FormatParts.None or FormatParts.All) && (part & one) != 0)
                Styles.Include(Styles.FindNamedStyle(name)!, one, included);
        }
        Touched();
    }
}
