using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The font of what has a look: of cells, of characters, of a style, of a rule. Null for what differs among the cells.</summary>
sealed class FontObject(LookTarget target) : BookPart(target.Book)
{
    static readonly Choices<UnderlineStyle> Underlines = new((UnderlineStyle.None, -4142), (UnderlineStyle.Single, 2), (UnderlineStyle.Double, -4119), (UnderlineStyle.SingleAccounting, 4), (UnderlineStyle.DoubleAccounting, 5));

    static readonly Choices<FontScheme> Schemes = new((FontScheme.None, 0), (FontScheme.Major, 1), (FontScheme.Minor, 2));

    /// <summary>The color of the letters of hints among those of the palette, which notes begin with; the numbers macros see are seven less (measured: 74).</summary>
    const uint HintInk = 81;
    const int Special = 7;

    public static readonly VbaType Described = VbaType.Of<FontObject>("Font", t =>
    {
        Switch(t, "Bold", l => l.Bold, on => new FormatChange { Bold = on });
        Switch(t, "Italic", l => l.Italic, on => new FormatChange { Italic = on });
        Switch(t, "Strikethrough", l => l.Strike, on => new FormatChange { Strike = on });
        Switch(t, "OutlineFont", l => l.Outline, on => new FormatChange { FontOutline = on });
        Switch(t, "Shadow", l => l.Shadow, on => new FormatChange { FontShadow = on });
        Switch(t, "Superscript", l => l.VerticalAlign is { } align ? align == FontVerticalAlign.Superscript : null, on => new FormatChange { VerticalAlign = on ? FontVerticalAlign.Superscript : FontVerticalAlign.Baseline });
        Switch(t, "Subscript", l => l.VerticalAlign is { } align ? align == FontVerticalAlign.Subscript : null, on => new FormatChange { VerticalAlign = on ? FontVerticalAlign.Subscript : FontVerticalAlign.Baseline });
        t.Hide("OutlineFont");
        t.Hide("Shadow");
        t.Property("Name", o => o.Look.Read(l => l.FontName), (o, value) =>
        {
            // No name changes nothing (measured).
            if (!value.IsNull && value.ToText() is { Length: > 0 } name)
                o.Change("Name", new FormatChange { FontName = name });
        });
        t.Property("Size", o => o.Look.Read(l => l.FontSize, size => size), (o, value) =>
        {
            if (value.IsNull)
                return;
            var size = o.Taken("Size", value, v => v.ToDouble());
            if (!(size >= 1 && size <= 409))
                throw ExcelErrors.CannotSet("Size", "Font");
            // In quarters, as files of the older format kept it, would be rounding: Excel keeps 12.4 (measured).
            o.Change("Size", new FormatChange { FontSize = size });
        });
        t.Property("Underline", o => o.Look.Read(l => l.Underline, style => Underlines.Of(style)), (o, value) =>
        {
            if (value.IsNull)
                return;
            var style = value.Kind == VbaKind.Boolean ? value.ToBoolean() ? UnderlineStyle.Single : UnderlineStyle.None : Underlines.Get(value, "Underline", "Font");
            o.Change("Underline", new FormatChange { Underline = style });
        });
        t.Property("FontStyle", o => o.Style(), (o, value) =>
        {
            if (value.IsNull)
                return;
            var (bold, italic) = StyleNames.Read(value.ToText());
            o.Change("FontStyle", new FormatChange { Bold = bold, Italic = italic });
        });
        t.Property("Color", o => o.Look.Read(l => l.FontColor, color => (double)(o.Look.Number(color) ?? 0)), (o, value) =>
        {
            if (!value.IsNull)
                o.Change("Color", new FormatChange { FontColor = LookTarget.ColorOf(value) });
        });
        t.Property("ColorIndex", o => o.Look.Read(l => l.FontColor, color => color is { Kind: ColorKind.Indexed, Value: HintInk } ? (int)HintInk - Special : LookTarget.IsAutomatic(color) ? Automatic : o.Look.Nearest(color)), (o, value) =>
        {
            if (value.IsNull)
                return;
            var number = value.ToInt32();
            o.Change("ColorIndex", new FormatChange { FontColor = number is Automatic or 0 or NoColor ? StyleColor.Automatic : o.Look.FromPalette(number) });
        });
        // A color that is not the theme's has no number: error 5 (measured), Null where cells differ.
        t.Property("ThemeColor", o => !o.Look.Same(l => l.FontColor, out var color) ? VbaValue.Null : color.Kind == ColorKind.Theme ? color.Index + 1 : throw ExcelErrors.Invalid(), (o, value) =>
        {
            if (!value.IsNull)
                o.Change("ThemeColor", new FormatChange { FontColor = LookTarget.FromTheme(value) });
        });
        t.Property("TintAndShade", o => o.Look.Read(l => l.FontColor, color => color.Tint), (o, value) =>
        {
            if (!value.IsNull)
                o.Look.Change(l => new FormatChange { FontColor = LookTarget.Shaded(l.FontColor ?? StyleColor.Automatic, value) });
        });
        t.Property("ThemeFont As XlThemeFont", o => o.Look.Read(l => l.Scheme, scheme => Schemes.Of(scheme)), (o, value) => o.Change("ThemeFont", new FormatChange { FontScheme = Schemes.Get(value, "ThemeFont", "Font") }));
        // Whether the ground of the letters is opaque is a matter of charts.
        t.Kept("Background", VbaValue.Null);
        t.Inherits(Shared);
    });

    const int Automatic = -4105, NoColor = -4142;

    LookTarget Look => target;

    public override VbaType Type => Described;

    public override VbaObject? Parent => target.Owner;

    static void Switch(VbaTypeBuilder<FontObject> t, string name, Func<Formatting, bool?> of, Func<bool, FormatChange> change) =>
        t.Property(name, o => o.Look.Read(of), (o, value) =>
        {
            // Null leaves all as it is (measured), so that what was read of cells that differ can be written back.
            if (value.IsNull)
                o.Look.Forget(name);
            else
                o.Change(name, change(o.Taken(name, value, v => v.ToBoolean())));
        });

    /// <summary>A value as the type a property takes.</summary>
    /// <exception cref="VbaException">Error 1004: it is no such value.</exception>
    T Taken<T>(string property, VbaValue value, Func<VbaValue, T> read)
    {
        try
        {
            return read(value);
        }
        catch (VbaException)
        {
            throw ExcelErrors.CannotSet(property, "Font");
        }
    }

    void Change(string property, FormatChange change)
    {
        try
        {
            target.Change(change);
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException)
        {
            throw ExcelErrors.Failed(e is InvalidOperationException ? e.Message : ExcelErrors.CannotSet(property, "Font").Message);
        }
    }

    VbaValue Style()
    {
        if (!target.Same(l => l.Bold is { } bold && l.Italic is { } italic ? (bold, italic) : ((bool, bool)?)null, out var style))
            return VbaValue.Null;
        return StyleNames.Write(style.Item1, style.Item2, Book.Culture);
    }
}

/// <summary>The words for bold and italic: Excel gives them in the user's language and takes them in it or in English (measured in German).</summary>
static class StyleNames
{
    /// <summary>For some languages the words for regular, bold, italic and both; the others get the English ones.</summary>
    static readonly Dictionary<string, string[]> Words = new(StringComparer.OrdinalIgnoreCase)
    {
        ["en"] = ["Regular", "Bold", "Italic", "Bold Italic"],
        ["de"] = ["Standard", "Fett", "Kursiv", "Fett Kursiv"],
    };

    public static string Write(bool bold, bool italic, Culture culture)
    {
        var language = culture.Name is { Length: >= 2 } name ? name[..2] : "en";
        return Words.GetValueOrDefault(language, Words["en"])[(bold ? 1 : 0) + (italic ? 2 : 0)];
    }

    /// <summary>What a style's name says; one nobody knows is the regular one (measured).</summary>
    public static (bool Bold, bool Italic) Read(string text)
    {
        foreach (var names in Words.Values)
        {
            for (var i = 0; i < names.Length; i++)
            {
                if (names[i].Equals(text.Trim(), StringComparison.OrdinalIgnoreCase))
                    return (i is 1 or 3, i is 2 or 3);
            }
        }
        return default;
    }
}
