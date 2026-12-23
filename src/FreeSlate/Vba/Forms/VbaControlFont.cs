using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba;

/// <summary>The font of a dialog or of a control in it. It is a value: a control gets another one as a whole (<c>button.Font = button.Font with { Bold = true }</c>).</summary>
/// <param name="Name">The family, "Tahoma" for new controls.</param>
/// <param name="Size">The size in points.</param>
public sealed record VbaControlFont(string Name, double Size)
{
    /// <summary>How heavy it is: 400 is normal, 700 bold.</summary>
    public int Weight { get; init; } = 400;

    public bool Bold
    {
        get => Weight > 550;
        init => Weight = value ? 700 : 400;
    }

    public bool Italic { get; init; }

    public bool Underline { get; init; }

    public bool Strikethrough { get; init; }

    /// <summary>The set of signs as Windows counts them: 0 for Western European ones, 1 for the system's own, 204 for Cyrillic ones.</summary>
    public int Charset { get; init; }

    /// <summary>What the file says about the shape of the font; 0 for nothing.</summary>
    internal int Pitch { get; init; }

    /// <summary>The font of new dialogs and controls.</summary>
    internal static readonly VbaControlFont Standard = new("Tahoma", 8.25) { Pitch = 2 };

    /// <summary>What a control has where the file names no font.</summary>
    const string Unnamed = "MS Sans Serif";

    internal static VbaControlFont Of(FormRecord look) => new(look.Text("FontName") is { Length: > 0 } name ? name : Unnamed, look.Number("FontHeight") / 20.0)
    {
        Weight = look.Bit("FontEffects", 0) ? (int)Math.Max(700, look.Number("FontWeight")) : (int)look.Number("FontWeight"),
        Italic = look.Bit("FontEffects", 1), Underline = look.Bit("FontEffects", 2), Strikethrough = look.Bit("FontEffects", 3),
        Charset = (int)look.Number("FontCharSet"), Pitch = (int)look.Number("FontPitchAndFamily"),
    };

    internal void Put(FormRecord look)
    {
        look["FontName"] = Name == Unnamed ? null : Name;
        look["FontHeight"] = (long)Math.Round(Size * 20);
        look["FontWeight"] = (long)Weight;
        look.Set("FontEffects", 0, Bold);
        look.Set("FontEffects", 1, Italic);
        look.Set("FontEffects", 2, Underline);
        look.Set("FontEffects", 3, Strikethrough);
        look["FontCharSet"] = (long)Charset;
        look["FontPitchAndFamily"] = (long)Pitch;
    }
}
