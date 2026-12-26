using System.Runtime.CompilerServices;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The fonts a workbook is measured, shown and printed in: the computer's, or those a program gives it (Workbook.Fonts); one
/// for each locator, whoever asks.
/// </summary>
sealed class BookFonts
{
    static readonly ConditionalWeakTable<FontLocator, BookFonts> known = [];

    /// <summary>The computer's fonts.</summary>
    public static BookFonts Default { get; } = new(FontLocator.Default, null);

    readonly TextMeasurer? measurer;

    BookFonts(FontLocator locator, TextMeasurer? measurer) => (Locator, Resolver, this.measurer) = (locator, FontResolver.Of(locator), measurer);

    public static BookFonts Of(FontLocator? fonts) =>
        fonts == null || ReferenceEquals(fonts, FontLocator.Default) ? Default : known.GetValue(fonts, locator => new BookFonts(locator, new FontFileMeasurer(locator)));

    public FontLocator Locator { get; }

    public FontResolver Resolver { get; }

    /// <summary>What measures their characters on the screen: <see cref="TextMeasurer.Default"/> for the computer's, which a program may have replaced.</summary>
    public TextMeasurer Measurer => measurer ?? TextMeasurer.Default;

    /// <summary>
    /// The font Excel prints a family in: the family, or a font with its widths, else the one Windows gives Excel in its
    /// place, Arial, or Courier New for a font whose characters are all of one width (kind 3), as Excel measures them
    /// (see TextMeasurer): LibreOffice's Liberation Sans prints in Arial (chart2-xlsx/testSecondaryAxis).
    /// </summary>
    public ResolvedFont Font(string family, int kind, bool bold, bool italic) =>
        Resolver.TryResolveFamily(family, bold, italic) ?? Resolver.Resolve(kind == 3 ? "Courier New" : "Arial", bold, italic);
}
