using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>ColorFormat: a color of a fill, a line, letters or an effect.</summary>
/// <param name="unset">What Type tells of a color nobody set.</param>
/// <param name="ofNote">Which color it is of the box of a note, whose colors say the numbers they were given by.</param>
sealed class ColorObject(VbaObject owner, LookPlaces places, Func<FormatPlace, ColorSlot> slot, int unset = 1, Func<FormatPlace, (bool Is, int? Color)>? automatic = null,
    NoteBox.Painted? ofNote = null) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ColorObject>("ColorFormat", t =>
    {
        t.Property("RGB As Long", o => o.Told(p => o.Automatic(p) is (true, var usual) ? usual is null or MixedChoice ? 0 : usual.Value : o.Slot(p).Value ?? MixedColor, MixedColor), (o, value) =>
        {
            var color = (int)((long)value.ToDouble() & 0xFFFFFF);
            o.Each(p => o.Slot(p).Set(DrawingColors.Rgb(color)));
        });
        t.Default("RGB");
        t.Get("Type As MsoColorType", o => o.Choice(p => p is NotePlace { Box: var box } && o.OfNote is { } which ? box.NumberOf(which) != null ? 2 : 1 : o.Automatic(p) is (true, var usual) ? usual != null ? 1 : MixedChoice : o.Slot(p) is { Element: var color } one ? color == null ? one.Value == null ? MixedChoice : o.Unset
            : DrawingColors.ThemeNumber(color) > 0 || DrawingColors.SchemeNumber(color) != null ? 2 : 1 : MixedChoice));
        t.Property("SchemeColor As Long", o => o.Choice(p => p is NotePlace { Box: var box } && o.OfNote is { } which ? box.NumberOf(which) ?? throw new VbaException(VbaErrors.PermissionDenied) : o.Slot(p) is { Element: var color, Value: { } value } ? DrawingColors.SchemeNumber(color) ?? o.Nearest(value) + 7 : MixedChoice), (o, value) =>
        {
            var number = value.ToInt32();
            o.Each(p =>
            {
                if (DrawingColors.Scheme(o.Book, number, ofNote: p.IsNote) is not { } color)
                    throw DrawingErrors.Bad();
                if (p is NotePlace { Box: var box } && o.OfNote is { } which)
                    box.Paint(which, number);
                else
                    o.Slot(p).Set(color);
            });
        });
        t.Property("ObjectThemeColor As MsoThemeColorIndex", o => o.Choice(p => o.Automatic(p) is (true, var usual) ? usual != null ? 0 : MixedChoice : o.Slot(p) is { Value: not null, Element: var color } ? DrawingColors.ThemeNumber(color) : MixedChoice), (o, value) =>
        {
            var number = value.ToInt32();
            o.Each(p => o.Slot(p).Set(DrawingColors.Theme(number) ?? throw DrawingErrors.Bad()));
        });
        t.Property("TintAndShade As Single", o => o.Number(p => p is NotePlace { Box: var box } && o.OfNote is { } which ? box.TintOf(which) : o.Automatic(p).Is ? 0 : DrawingColors.Tint(o.Slot(p).Element)), (o, value) =>
        {
            var tint = Within(value, -1, 1);
            o.Each(p =>
            {
                if (p is NotePlace { Box: var box } && o.OfNote is { } which)
                    box.Paint(which, null, tint);
                else
                    o.Slot(p).Alter(c => DrawingColors.SetTint(c, tint));
            });
        });
        t.Property("Brightness As Single", o => o.Number(p => o.Automatic(p).Is ? 0 : DrawingColors.Brightness(o.Slot(p).Element)), (o, value) =>
        {
            var brightness = Within(value, -1, 1);
            o.Each(p => o.Slot(p).Alter(c => DrawingColors.SetBrightness(c, brightness)));
        });
        t.Inherits(Shared);
    });

    ColorSlot Slot(FormatPlace place) => slot(place);

    NoteBox.Painted? OfNote => ofNote;

    /// <summary>The colors of notes know nothing of the theme (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (member.Name is "ObjectThemeColor" or "Brightness" && ofNote != null && IsOfNote)
            throw ExcelErrors.NotDone(member.Name + " of a note's color");
    }

    int Unset => unset;

    /// <summary>Whether the chart gives the color by itself, and which: none for what is not drawn.</summary>
    (bool Is, int? Color) Automatic(FormatPlace place) => automatic?.Invoke(place) ?? (false, null);

    /// <summary>
    /// The index of the palette's color that is told for another: near in hue first of all, then in brightness, then in saturation. Decided after ten colors measured (a dark green of 25, 107, 36 is told as
    /// 51, 153, 102 and not as 0, 128, 0; a gray violet of 150, 96, 125 as 153, 51, 102 and not as gray), which leave little room for how much each counts.
    /// </summary>
    int Nearest(int color)
    {
        const double Hues = 6, Lights = 3;
        var (best, least) = (1, double.MaxValue);
        var (hue, saturation, light) = Parts(color);
        for (var index = 1; index <= Colors.Count; index++)
        {
            var (h, s, l) = Parts(Colors.OfIndex(Book, index));
            var distance = Hues * (h - hue) * (h - hue) + (s - saturation) * (s - saturation) + Lights * (l - light) * (l - light);
            if (distance < least - 1e-9)
                (best, least) = (index, distance);
        }
        return best;

        static (double Hue, double Saturation, double Light) Parts(int color)
        {
            var (r, g, b) = ((color & 0xFF) / 255.0, (color >> 8 & 0xFF) / 255.0, (color >> 16 & 0xFF) / 255.0);
            var (most, few) = (Math.Max(r, Math.Max(g, b)), Math.Min(r, Math.Min(g, b)));
            var (range, light) = (most - few, (most + few) / 2);
            // Steps of 240 and the hue of gray are those of the color dialogs of Windows.
            if (range == 0)
                return (160 / 240.0, 0, Math.Round(light * 240) / 240);
            var hue = most == r ? (g - b) / range + (g < b ? 6 : 0) : most == g ? (b - r) / range + 2 : (r - g) / range + 4;
            return (Math.Round(hue * 40) / 240, Math.Round(range / (1 - Math.Abs(2 * light - 1)) * 240) / 240, Math.Round(light * 240) / 240);
        }
    }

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
