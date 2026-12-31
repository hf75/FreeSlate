using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>LineFormat: the line around something, or a line itself.</summary>
/// <param name="owner">What it is the line of.</param>
/// <param name="places">Where it is said.</param>
/// <param name="ends">Whether the line has two ends that can carry arrowheads.</param>
sealed class LineObject(VbaObject owner, LookPlaces places, bool ends = false) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<LineObject>("LineFormat", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Tri(p => o.Places.LineOf(p) != null || Line(p).Visible), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Line(p).Visible = on || p.StaysSeen && Line(p).Visible);
        });
        t.Property("ForeColor As ColorFormat", o => o.Fore, (o, value) => o.Fore.Take(value));
        t.Property("BackColor As ColorFormat", o => o.Back, (o, value) => o.Back.Take(value));
        t.Set("ForeColor As ColorFormat", (o, value) => o.Fore.Take(value));
        t.Set("BackColor As ColorFormat", (o, value) => o.Back.Take(value));
        t.Property("Weight As Single", o => o.Number(p => o.Places.LineOf(p) is { } usual ? usual.Line == null ? null : p.Properties?.Element(Dml.A + "ln")?.Attribute("w") != null ? Line(p).Weight : usual.Weight : Line(p) is { Visible: true } line || o.Places.Automatic == null ? Line(p).Weight : null), (o, value) =>
        {
            var width = Within(value, 0, 1584);
            o.Each(p =>
            {
                // A piece of a chart gets a line by its width (measured: vbaexcel3/12, Areas).
                if (o.Places.Automatic != null && o.Places.LineOf(p) == null && !Line(p).Visible && !Line(p).IsNone)
                    Line(p).Visible = true;
                Line(p).Weight = width;
            });
        });
        t.Property("DashStyle As MsoLineDashStyle", o => o.Choice(p => o.Places.LineOf(p) is { } usual ? usual.Line == null ? MixedChoice : Line(p).Dash ?? 1 : o.Places.Automatic != null && !Line(p).Visible ? MixedChoice : Line(p).Dash ?? MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, LineFormat.DashCount);
            o.Each(p => Line(p).Dash = number);
        });
        t.Property("Style As MsoLineStyle", o => o.Choice(p => o.Places.LineOf(p) is { } usual ? usual.Line == null ? MixedChoice : Line(p).Compound ?? 1 : o.Places.Automatic != null && !Line(p).Visible ? MixedChoice : Line(p).Compound ?? MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, LineFormat.CompoundCount);
            o.Each(p => Line(p).Compound = number);
        });
        t.Property("Transparency As Single", o => o.Number(p => o.Places.LineOf(p) != null || o.Places.Automatic != null && !Line(p).Visible ? null : Line(p).Transparency), (o, value) =>
        {
            var part = Within(value, 0, 1);
            o.Each(p => Line(p).Transparency = part);
        });
        t.Property("Pattern As MsoPatternType", o => o.Choice(p => Line(p).Pattern is > 0 and var number ? number : MixedChoice), (o, value) =>
        {
            var number = Whole(value, 1, 54);
            o.Each(p => Line(p).Pattern = number);
        });
        t.Property("InsetPen As MsoTriState", o => o.Tri(p => Line(p).Inset), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Line(p).Inset = on);
        });
        foreach (var begins in new[] { true, false })
        {
            var name = begins ? "Begin" : "End";
            t.Property(name + "ArrowheadStyle As MsoArrowheadStyle", o => o.Choice(p => Line(p).Head(begins)), (o, value) =>
            {
                var number = o.Ends ? Whole(value, 1, LineFormat.HeadCount) : throw DrawingErrors.Bad();
                o.Each(p => Line(p).SetHead(begins, number));
            });
            foreach (var length in new[] { true, false })
            {
                t.Property(length ? name + "ArrowheadLength As MsoArrowheadLength" : name + "ArrowheadWidth As MsoArrowheadWidth", o => o.Choice(p => Line(p).HeadSize(begins, length)), (o, value) =>
                {
                    var number = o.Ends ? Whole(value, 1, 3) : throw DrawingErrors.Bad();
                    o.Each(p => Line(p).SetHeadSize(begins, length, number));
                });
            }
        }
        t.Inherits(Shared);
    });

    static LineFormat Line(FormatPlace place) => new(place);

    bool Ends => ends;

    ColorObject Fore => new(this, Places, p => Line(p).Fore, automatic: p => Places.LineOf(p) is { } usual ? (true, usual.Line) : Places.Automatic != null && !Line(p).Visible ? (true, 0xFFFFFF) : (false, null), ofNote: NoteBox.Painted.Line);

    ColorObject Back => new(this, Places, p => Line(p).Back);

    public override VbaType Type => Described;
}
