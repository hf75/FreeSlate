using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>ColorFormat: a color of a fill, a line, letters or an effect.</summary>
sealed class ColorObject(VbaObject owner, LookPlaces places, Func<FormatPlace, ColorSlot> slot) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ColorObject>("ColorFormat", t =>
    {
        t.Property("RGB As MsoRGBType", o => o.Told(p => o.Slot(p).Value ?? MixedColor, MixedColor), (o, value) =>
        {
            var color = (int)((long)value.ToDouble() & 0xFFFFFF);
            o.Each(p => o.Slot(p).Set(DrawingColors.Rgb(color)));
        });
        t.Default("RGB");
        t.Get("Type As MsoColorType", o => o.Choice(p => o.Slot(p) is { Element: var color } one ? color == null ? one.Value == null ? MixedChoice : 1
            : DrawingColors.ThemeNumber(color) > 0 || DrawingColors.SchemeNumber(color) != null ? 2 : 1 : MixedChoice));
        t.Property("SchemeColor As Long", o => o.Choice(p => o.Slot(p) is { Element: var color, Value: { } value } ? DrawingColors.SchemeNumber(color) ?? Colors.Nearest(o.Book, value) + 7 : MixedChoice), (o, value) =>
        {
            var number = value.ToInt32();
            o.Each(p => o.Slot(p).Set(DrawingColors.Scheme(o.Book, number) ?? throw DrawingErrors.Bad()));
        });
        t.Property("ObjectThemeColor As MsoThemeColorIndex", o => o.Choice(p => o.Slot(p) is { Value: not null, Element: var color } ? DrawingColors.ThemeNumber(color) : MixedChoice), (o, value) =>
        {
            var number = value.ToInt32();
            o.Each(p => o.Slot(p).Set(DrawingColors.Theme(number) ?? throw DrawingErrors.Bad()));
        });
        t.Property("TintAndShade As Single", o => o.Number(p => DrawingColors.Tint(o.Slot(p).Element)), (o, value) =>
        {
            var tint = Within(value, -1, 1);
            o.Each(p => o.Slot(p).Alter(c => DrawingColors.SetTint(c, tint)));
        });
        t.Property("Brightness As Single", o => o.Number(p => DrawingColors.Brightness(o.Slot(p).Element)), (o, value) =>
        {
            var brightness = Within(value, -1, 1);
            o.Each(p => o.Slot(p).Alter(c => DrawingColors.SetBrightness(c, brightness)));
        });
        t.Inherits(Shared);
    });

    ColorSlot Slot(FormatPlace place) => slot(place);

    public override VbaType Type => Described;

    /// <summary>Takes over the color of another object, as "Set a.ForeColor = b" and "a.ForeColor = b" do.</summary>
    public void Take(VbaValue value)
    {
        if (value.AsObject is ColorObject other)
        {
            if (other.Places.Find(false).FirstOrDefault() is { } from && other.Slot(from).Element is { } color)
                Each(p => Slot(p).Set(new System.Xml.Linq.XElement(color)));
            return;
        }
        var rgb = (int)((long)value.ToDouble() & 0xFFFFFF);
        Each(p => Slot(p).Set(DrawingColors.Rgb(rgb)));
    }
}
