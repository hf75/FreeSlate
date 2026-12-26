using FreeSlate.Fonts;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The lists of words, beside the days and months, that a fill goes on with and pivot tables sort by; Excel keeps its own with the user's settings.</summary>
    public CustomLists CustomLists { get; } = new();

    Stylesheet? styles;
    TextMeasurer? measurer;

    /// <summary>The part of the formats, named by the workbook's relationships; null where it has none.</summary>
    string? StylesPart => Package.FirstRelationship(part, "styles") is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;

    /// <summary>The part of the property bags cell formats name (see CellControls); null where the workbook has none.</summary>
    string? ControlsPart => Package.FirstRelationship(part, "FeaturePropertyBag") is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;

    /// <summary>
    /// The workbook's formats: number formats, fonts, fills, borders, the cell formats cells name by their place, named
    /// styles, differential formats, the palette and the theme's colors.
    /// </summary>
    public Stylesheet Styles
    {
        get
        {
            if (styles != null)
                return styles;
            var theme = Package.FirstRelationship(part, "theme") is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;
            styles = Stylesheet.Read(StylesPart is { } name ? Package.ReadBytes(name) : null, theme == null ? null : Package.ReadBytes(theme), ControlsPart is { } bags ? Package.ReadBytes(bags) : null);
            (styles.Journal, styles.Owner) = (Journal, this);
            return styles;
        }
    }

    /// <summary>
    /// What measures the texts cells show: how much of a number fits a column depends on the widths of its font's
    /// characters on the screen. <see cref="TextMeasurer.Default"/>, or one for the workbook's own <see cref="Fonts"/>, unless
    /// it is given another.
    /// </summary>
    public TextMeasurer TextMeasurer
    {
        get => measurer ?? Faces.Measurer;
        set => measurer = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Where the fonts are that the workbook is measured, shown and printed in, with its charts, shapes and dialogs: the
    /// computer's (<see cref="FontLocator.Default"/>), or those a program brings. It is set before the workbook is shown.
    /// </summary>
    public FontLocator Fonts
    {
        get => Faces.Locator;
        set => Faces = BookFonts.Of(value ?? throw new ArgumentNullException(nameof(value)));
    }

    internal BookFonts Faces { get; private set; } = BookFonts.Default;

    /// <summary>Writes the styles part where the workbook gained formats.</summary>
    void SaveStyles(Dictionary<string, byte[]?> parts)
    {
        if (styles is not { Changed: true })
            return;
        var name = StylesPart;
        if (name == null)
        {
            name = PackageParts.Sibling(part, "styles.xml");
            PackageParts.Add(Package, parts, part, name, "styles", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        }
        parts[name] = styles.Write(Package.Exists(name) ? Package.ReadBytes(name) : null, markup.Root!.Name.NamespaceName);
        if (!styles.Controls.Changed)
            return;
        var controls = ControlsPart;
        if (controls == null)
        {
            controls = PackageParts.Sibling(part, "featurePropertyBag/featurePropertyBag.xml");
            PackageParts.Add(Package, parts, part, controls, "FeaturePropertyBag", CellControls.ContentType, CellControls.Relationship);
        }
        parts[controls] = styles.Controls.Write(Package.Exists(controls) ? Package.ReadBytes(controls) : null);
    }
}
