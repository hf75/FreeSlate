namespace FreeSlate.Vba;

/// <summary>A font as programs make and change it (StdFont): a name, a size, and how it looks.</summary>
public sealed class VbaFont : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<VbaFont>("Font", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Change("Name", () => o.Name = value));
        t.Property("Size As Currency", o => VbaValue.Currency((long)Math.Round(o.Size * 10000)), (o, value) => o.Change("Size", () => o.Size = o.Sized(value)));
        t.Property("Bold As Boolean", o => o.IsBold, (o, value) => o.Change("Bold", () => o.IsBold = value));
        t.Property("Italic As Boolean", o => o.IsItalic, (o, value) => o.Change("Italic", () => o.IsItalic = value));
        t.Property("Underline As Boolean", o => o.IsUnderlined, (o, value) => o.Change("Underline", () => o.IsUnderlined = value));
        t.Property("Strikethrough As Boolean", o => o.IsStruckThrough, (o, value) => o.Change("Strikethrough", () => o.IsStruckThrough = value));
        t.Property("Weight As Integer", o => VbaValue.Integer((short)o.Weight), (o, value) => o.Change("Weight", () => o.Weight = value));
        t.Property("Charset As Integer", o => VbaValue.Integer((short)o.Charset), (o, value) => o.Change("Charset", () => o.Charset = value));
        t.Default("Name");
        t.Create(Whole);
    });

    public override VbaType Type => Described;

    /// <summary>What TypeName gives, where that is not "Font".</summary>
    internal string? Told { get; init; }

    public override string TypeName => Told ?? base.TypeName;

    /// <summary>Whether a program made it itself: then it has whole pixels at 96 to the inch (measured: 20 points become 20.25).</summary>
    bool isWhole;

    internal static VbaFont Whole() => new() { isWhole = true };

    double Sized(double size) => isWhole ? Math.Round(size * 96 / 72, MidpointRounding.AwayFromZero) * 0.75 : size;

    public string Name { get; set; } = "MS Sans Serif";

    /// <summary>The size in points.</summary>
    public double Size { get; set; } = 8.25;

    /// <summary>How heavy the letters are, 400 for normal and 700 for bold ones.</summary>
    public int Weight { get; set; } = 400;

    public bool IsBold
    {
        get => Weight > 550;
        set => Weight = value ? 700 : 400;
    }

    public bool IsItalic { get; set; }
    public bool IsUnderlined { get; set; }
    public bool IsStruckThrough { get; set; }

    /// <summary>The number Windows gives the signs of a language, 0 for Western ones.</summary>
    public int Charset { get; set; }

    /// <summary>Tells that a program changed the font: whoever shows it draws it again.</summary>
    public event Action<string>? Changed;

    void Change(string property, Action change)
    {
        change();
        Changed?.Invoke(property);
    }
}
