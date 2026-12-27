using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>OfficeTheme: the colors and fonts of a workbook.</summary>
sealed class ThemeObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeObject>("OfficeTheme", t =>
    {
        t.Get("ThemeColorScheme As ThemeColorScheme", o => new ThemeColorsObject(o));
        t.Get("ThemeFontScheme As ThemeFontScheme", o => new ThemeFontSchemeObject(o));
        t.Get("ThemeEffectScheme As ThemeEffectScheme", o => new ThemeEffectsObject(o));
        t.Inherits(Shared);
    });

    /// <summary>Takes a part of the theme from a file of its own.</summary>
    public static async ValueTask Load(BookPart part, ThemeScheme scheme, VbaArguments a)
    {
        var file = part.Excel.FileOf(ExcelApplication.PathOf(a, a[0].ToText())) ?? throw (scheme == ThemeScheme.Effects ? DrawingErrors.Bad() : new VbaException(432));
        try
        {
            part.Book.ApplyThemeScheme(scheme, file);
        }
        catch (InvalidDataException)
        {
            throw DrawingErrors.Bad();
        }
        await part.Excel.Affected(part.Book);
    }

    /// <summary>Writes a part of the theme into a file of its own, which is called as the file is.</summary>
    public static void Save(BookPart part, ThemeScheme scheme, VbaArguments a)
    {
        var path = ExcelApplication.PathOf(a, a[0].ToText());
        if (!part.Excel.HasFolderOf(path))
            throw new VbaException(76);
        var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
        part.Excel.WriteFile(path, part.Book.SaveThemeScheme(scheme, name.LastIndexOf('.') is > 0 and var dot ? name[..dot] : name));
    }

    public override VbaType Type => Described;
}

/// <summary>ThemeColorScheme: the twelve colors, the dark and the light ones first (the workbook has each light one before its dark one).</summary>
sealed class ThemeColorsObject(ThemeObject theme) : BookPart(theme.Book)
{
    /// <summary>Where the colors stand in the workbook's theme, and their names there.</summary>
    static readonly int[] Places = [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11];

    static readonly string[] Names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    public static readonly VbaType Described = VbaType.Of<ThemeColorsObject>("ThemeColorScheme", t =>
    {
        t.Get("Count As Long", _ => Places.Length);
        t.Method("Colors(Index As MsoThemeColorSchemeIndex) As ThemeColor", (o, a) => new ThemeColorObject(o, a[0].ToInt32() is >= 1 and var place && place <= Places.Length ? place : throw DrawingErrors.Bad()));
        t.Default("Colors");
        t.Each(o => Enumerable.Range(1, Places.Length).Select(i => (VbaValue)new ThemeColorObject(o, i)));
        t.Method("GetCustomColor(Name As String) As Long", (_, _) => throw DrawingErrors.Bad());
        t.Method("Load(FileName As String)", (o, a) => ThemeObject.Load(o, ThemeScheme.Colors, a));
        t.Method("Save(FileName As String)", (o, a) => ThemeObject.Save(o, ThemeScheme.Colors, a));
        t.Inherits(Shared);
    });

    static int Part(double part) => (int)Math.Round(Math.Clamp(part, 0, 1) * 255);

    public int this[int place]
    {
        // What drawings are colored with: a file without a theme has the colors of Excel's own there (measured).
        get => Book.DrawingColors.Theme.Colors.TryGetValue(Names[place - 1], out var color) ? Part(color.R) | Part(color.G) << 8 | Part(color.B) << 16 : 0;
        set
        {
            var colors = Book.Theme.Colors.ToArray();
            for (var i = 0; i < Places.Length; i++)
                colors[Places[i]] = (uint)Colors.Turned((uint)this[i + 1]);
            colors[Places[place - 1]] = (uint)Colors.Turned((uint)value);
            Book.Theme = Book.Theme with { Colors = colors };
        }
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => theme;
}

sealed class ThemeColorObject(ThemeColorsObject colors, int place) : BookPart(colors.Book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeColorObject>("ThemeColor", t =>
    {
        t.Property("RGB As Long", o => o.All[o.Place], (o, value) => o.All[o.Place] = value.ToInt32() is >= 0 and <= 0xFFFFFF and var color ? color : throw DrawingErrors.Bad());
        t.Default("RGB");
        t.Get("ThemeColorSchemeIndex As MsoThemeColorSchemeIndex", o => o.Place);
        t.Inherits(Shared);
    });

    ThemeColorsObject All => colors;

    int Place => place;

    public override VbaType Type => Described;

    public override VbaObject? Parent => colors;
}

/// <summary>ThemeFontScheme: the font of headings and that of all else.</summary>
sealed class ThemeFontSchemeObject(ThemeObject theme) : BookPart(theme.Book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeFontSchemeObject>("ThemeFontScheme", t =>
    {
        t.Get("MajorFont As ThemeFonts", o => new ThemeFontsObject(o, true));
        t.Get("MinorFont As ThemeFonts", o => new ThemeFontsObject(o, false));
        t.Method("Load(FileName As String)", (o, a) => ThemeObject.Load(o, ThemeScheme.Fonts, a));
        t.Method("Save(FileName As String)", (o, a) => ThemeObject.Save(o, ThemeScheme.Fonts, a));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => theme;
}

sealed class ThemeFontsObject(ThemeFontSchemeObject scheme, bool major) : BookPart(scheme.Book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeFontsObject>("ThemeFonts", t =>
    {
        t.Get("Count As Long", _ => 3);
        t.Method("Item(Index As MsoFontLanguageIndex) As ThemeFont", (o, a) => new ThemeFontObject(o, a[0].ToInt32() is >= 1 and <= 3 and var place ? place : throw DrawingErrors.Bad()));
        t.Default("Item");
        t.Each(o => Enumerable.Range(1, 3).Select(i => (VbaValue)new ThemeFontObject(o, i)));
        t.Inherits(Shared);
    });

    public bool Major => major;

    public override VbaType Type => Described;

    public override VbaObject? Parent => scheme;
}

/// <summary>ThemeFont: the font for latin letters (1); those for the letters of right-to-left and east Asian languages are none here (2, 3).</summary>
sealed class ThemeFontObject(ThemeFontsObject fonts, int place) : BookPart(fonts.Book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeFontObject>("ThemeFont", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Name = value.ToText());
        t.Default("Name");
        t.Inherits(Shared);
    });

    string Name
    {
        get => place != 1 ? "" : fonts.Major ? Book.DrawingColors.Theme.MajorLatin : Book.DrawingColors.Theme.MinorLatin;
        set
        {
            if (place == 1)
                Book.Theme = fonts.Major ? Book.Theme with { HeadingFont = value } : Book.Theme with { BodyFont = value };
        }
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => fonts;
}

sealed class ThemeEffectsObject(ThemeObject theme) : BookPart(theme.Book)
{
    public static readonly VbaType Described = VbaType.Of<ThemeEffectsObject>("ThemeEffectScheme", t =>
    {
        t.Method("Load(FileName As String)", (o, a) => ThemeObject.Load(o, ThemeScheme.Effects, a));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => theme;
}
