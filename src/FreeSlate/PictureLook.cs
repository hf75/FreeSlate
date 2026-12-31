using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

/// <summary>Shades of one color a picture is shown in: from black to the color, or where it is <paramref name="Light"/> from the color to white (the dark and the light row of PowerPoint's Recolor).</summary>
public readonly record struct PictureTint(StyleColor Color, bool Light = false);

/// <summary>
/// How a picture is shown (catalog: picture.basic, picture.recolor): brighter, paler, in other colors, let through. The picture itself stays as it was taken in, so everything can be taken back. Values and
/// markup are those of PowerPoint's object model (PowerPoint 365); what its newer corrections and artistic effects did to a picture stands in the picture itself and is not changed.
/// </summary>
public sealed class PictureLook
{
    static readonly XNamespace A = Dml.A;
    readonly Func<XElement?> blip;
    readonly Action<Action> change;

    internal PictureLook(Func<XElement?> blip, Action<Action> change) => (this.blip, this.change) = (blip, change);

    XElement Blip => blip() ?? throw new InvalidOperationException("The object shows no picture.");

    /// <summary>
    /// Changes one of what is done to the picture's colors; these stand before the picture's extensions, in the order they were given. The color left out comes first: it is looked for among the picture's own.
    /// </summary>
    void Effect(string name, XElement? effect)
    {
        var picture = Blip;
        picture.Elements(A + name).Remove();
        if (effect == null)
            return;
        if (name == "clrChange")
            picture.AddFirst(effect);
        else if (picture.Element(A + "extLst") is { } extensions)
            extensions.AddBeforeSelf(effect);
        else
            picture.Add(effect);
    }

    double Light(string side) => 0.5 + Dml.Number(blip()?.Element(A + "lum"), side, 0) / 200000;

    void Light(string side, double value)
    {
        if (!(value is >= 0 and <= 1))
            throw new ArgumentOutOfRangeException(nameof(value), value, "Brightness and contrast go from 0 to 1; 0.5 leaves the picture as it is.");
        change(() =>
        {
            var light = Blip.Element(A + "lum") is { } there ? new XElement(there) : new XElement(A + "lum");
            light.SetAttributeValue(side, Math.Round((value - 0.5) * 200000) == 0 ? null : Dml.Text((value - 0.5) * 200000));
            Effect("lum", light.HasAttributes ? light : null);
        });
    }

    /// <summary>How bright it is, from 0 (black) to 1 (white); 0.5 leaves it as it is.</summary>
    public double Brightness { get => Light("bright"); set => Light("bright", value); }

    /// <summary>Its contrast, from 0 (gray) to 1; 0.5 leaves it as it is.</summary>
    public double Contrast { get => Light("contrast"); set => Light("contrast", value); }

    /// <summary>How its colors are shown. A brightness, a contrast and a tint of its own go when it is shown otherwise.</summary>
    public PictureColors Colors
    {
        get => blip()?.Element(A + "grayscl") != null ? PictureColors.Grayscale : blip()?.Element(A + "biLevel") != null ? PictureColors.BlackAndWhite
            : Math.Abs(Brightness - 0.85) < 1e-6 && Math.Abs(Contrast - 0.15) < 1e-6 ? PictureColors.Washout : PictureColors.Own;
        set
        {
            if (!Enum.IsDefined(value))
                throw new ArgumentOutOfRangeException(nameof(value));
            change(() =>
            {
                Effect("duotone", null);
                Effect("grayscl", value == PictureColors.Grayscale ? new XElement(A + "grayscl") : null);
                Effect("biLevel", value == PictureColors.BlackAndWhite ? new XElement(A + "biLevel", new XAttribute("thresh", "50000")) : null);
                Effect("lum", value == PictureColors.Washout ? new XElement(A + "lum", new XAttribute("bright", "70000"), new XAttribute("contrast", "-70000")) : null);
            });
        }
    }

    /// <summary>The one color the picture is shown in shades of; null where it has its own.</summary>
    public PictureTint? Tint
    {
        get
        {
            var ends = blip()?.Element(A + "duotone")?.Elements().ToList();
            if (ends is not [var dark, var bright])
                return null;
            var light = (string?)bright.Attribute("val") == "white";
            var shade = new XElement(light ? dark : bright);
            shade.Elements().Where(e => e.Name.LocalName is "tint" or "shade" or "satMod").Remove();
            return ShapeColors.Read(new XElement(A + "solidFill", shade)) is { } color ? new PictureTint(color, light) : null;
        }
        set => change(() =>
        {
            foreach (var other in new[] { "grayscl", "biLevel", "lum" })
                Effect(other, null);
            if (value is not var (color, light))
            {
                Effect("duotone", null);
                return;
            }
            var shade = new XElement(ShapeColors.Color(color));
            void Say(string name, int part) => shade.Add(new XElement(A + name, new XAttribute("val", part)));
            XElement End(string name) => new(A + "prstClr", new XAttribute("val", name));
            Say(light ? "shade" : "tint", 45000);
            Say("satMod", light ? 135000 : 400000);
            Effect("duotone", light ? new XElement(A + "duotone", shade, End("white")) : new XElement(A + "duotone", End("black"), shade));
        });
    }

    /// <summary>How much of what lies beneath is seen through the picture, from 0 (nothing) to 1 (the picture is not seen).</summary>
    public double Transparency
    {
        get => blip()?.Element(A + "alphaModFix") is { } through ? 1 - Dml.Number(through, "amt", 100000) / 100000 : 0;
        set
        {
            if (!(value is >= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A picture is let through from 0 to 1.");
            change(() => Effect("alphaModFix", value == 0 ? null : new XElement(A + "alphaModFix", new XAttribute("amt", Dml.Text((1 - value) * 100000)))));
        }
    }

    /// <summary>The color of the picture that is left out (0xRRGGBB), as Set Transparent Color does; null for none.</summary>
    public uint? ClearColor
    {
        get => uint.TryParse((string?)blip()?.Element(A + "clrChange")?.Element(A + "clrFrom")?.Element(A + "srgbClr")?.Attribute("val"), System.Globalization.NumberStyles.HexNumber, null, out var color) ? color : null;
        set => change(() =>
        {
            XElement Said() => new(A + "srgbClr", new XAttribute("val", (value.Value & 0xFFFFFF).ToString("X6", System.Globalization.CultureInfo.InvariantCulture)));
            XElement Clear()
            {
                var clear = Said();
                clear.Add(new XElement(A + "alpha", new XAttribute("val", "0")));
                return clear;
            }
            Effect("clrChange", value == null ? null : new XElement(A + "clrChange", new XElement(A + "clrFrom", Said()), new XElement(A + "clrTo", Clear())));
        });
    }

    /// <summary>Takes back everything the members of this class did to the picture.</summary>
    public void Reset() => change(() =>
    {
        foreach (var name in new[] { "lum", "grayscl", "biLevel", "duotone", "alphaModFix", "clrChange" })
            Effect(name, null);
    });
}
