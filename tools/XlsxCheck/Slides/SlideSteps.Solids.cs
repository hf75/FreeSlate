using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Shapes, pictures and letters in space.
public sealed partial class SlideSteps
{
    void Solids()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape New(string name, string preset, int across, int down)
        {
            var shape = deck.AddShape(slide, preset, 40 + 230 * across, 50 + 170 * down, 150, 100, name);
            shape.Name = name;
            return shape;
        }
        static string Seen(ShapeSolid? solid) => solid == null ? "flat" : $"{N(solid.Depth)} {solid.Top?.Kind.ToString() ?? "-"} {solid.Bottom?.Kind.ToString() ?? "-"} {solid.Material} {solid.Camera}"
            + (solid.Turn is var (x, y, z) ? $" {N(x)}/{N(y)}/{N(z)}" : "") + (solid.Contour > 0 ? $" round {N(solid.Contour)} {Color(solid.ContourColor)}" : "") + (solid.DepthColor != null ? " " + Color(solid.DepthColor) : "")
            + (solid.FieldOfView is { } seen ? $" sees {N(seen)}" : "") + $" {solid.Light}" + (solid.LightAngle != 0 ? $" {N(solid.LightAngle)}" : "");
        string Of(PresentationDocument d, string name) => Seen(At(d, 1, name).Look.Solid);

        var bevel = New("Bevel", "roundRect", 0, 0);
        Does("a bevel", deck, () => bevel.Look.Solid = new ShapeSolid { Top = new ShapeBevel(BevelKind.Circle, 10, 5) }, d => Of(d, "Bevel"), "0 Circle - WarmMatte orthographicFront threePt");
        var deep = New("Deep", "rect", 1, 0);
        Does("a depth seen from above", deck, () => deep.Look.Solid = new ShapeSolid { Depth = 40, DepthColor = StyleColor.FromTheme(5), Camera = "isometricTopUp", Material = SolidMaterial.Plastic }, d => Of(d, "Deep"), "40 - - Plastic isometricTopUp theme 5 threePt");
        var turned = New("Turned", "star5", 2, 0);
        Does("turned in perspective", deck, () => turned.Look.Solid = new ShapeSolid { Depth = 20, Camera = "perspectiveFront", FieldOfView = 60, Turn = (40, 20, 10), Contour = 2, ContourColor = StyleColor.FromRgb(0x202020), Light = "harsh", LightAngle = 45 },
            d => Of(d, "Turned"), "20 - - WarmMatte perspectiveFront 40/20/10 round 2 202020 sees 60 harsh 45");
        var both = New("Both", "ellipse", 3, 0);
        Does("both faces cut, of metal", deck, () => both.Look.Solid = new ShapeSolid { Depth = 12, Top = new ShapeBevel(BevelKind.ArtDeco, 12, 8), Bottom = new ShapeBevel(BevelKind.Angle), Material = SolidMaterial.Metal, Camera = "obliqueTopRight" }, d => Of(d, "Both"), "12 ArtDeco Angle Metal obliqueTopRight threePt");
        var picture = deck.AddPicture(slide, Small, 40, 220, 150, 100);
        picture.Name = "Picture";
        Does("a picture", deck, () => picture.Look.Solid = new ShapeSolid { Top = new ShapeBevel(BevelKind.RelaxedInset, 8, 8), Camera = "perspectiveRight" }, d => Of(d, "Picture"), "0 RelaxedInset - WarmMatte perspectiveRight threePt");
        var letters = deck.AddTextBox(slide, 270, 220, 300, 80, "Solid");
        letters.Name = "Letters";
        letters.Format(new TextFormatting { Size = 60, Bold = true });
        Does("letters", deck, () => letters.Room.Solid = new ShapeSolid { Depth = 15, Top = new ShapeBevel(BevelKind.Circle, 3, 3), Camera = "obliqueTopLeft" }, d => Seen(At(d, 1, "Letters").Room.Solid), "15 Circle - WarmMatte obliqueTopLeft threePt");
        var flat = New("Flat", "rect", 3, 1);
        flat.Look.Solid = new ShapeSolid { Depth = 30 };
        Does("flat again", deck, () => flat.Look.Solid = null, d => Of(d, "Flat"), "flat");
        void Ask(string name, string path, object wanted) => Asks($"Slides[2].Shapes[\"{name}\"].ThreeD.{path}", wanted);
        Ask("Bevel", "Visible", -1);
        Ask("Bevel", "BevelTopType", 3);
        Ask("Bevel", "BevelTopInset", 10);
        Ask("Bevel", "BevelTopDepth", 5);
        Ask("Deep", "Depth", 40);
        Ask("Deep", "PresetCamera", 20);
        Ask("Deep", "PresetMaterial", 6);
        Ask("Deep", "ExtrusionColor.ObjectThemeColor", 6);
        Ask("Turned", "FieldOfView", 60);
        Ask("Turned", "ContourWidth", 2);
        Ask("Turned", "PresetLighting", 16);
        Ask("Turned", "LightAngle", 45);
        Ask("Both", "BevelTopType", 13);
        Ask("Both", "BevelBottomType", 6);
        Ask("Both", "PresetMaterial", 7);
        Ask("Picture", "BevelTopType", 2);
        Ask("Flat", "Visible", 0);
        Asks("Slides[2].Shapes[\"Letters\"].TextFrame2.ThreeD.Depth", 15);
        Keep("solids", deck);

        Refused<ArgumentException>("no such camera", () => bevel.Look.Solid = new ShapeSolid { Camera = "fromTheMoon" });
        Refused<ArgumentException>("no such light", () => bevel.Look.Solid = new ShapeSolid { Light = "candle" });
        Refused<ArgumentException>("a field of view without perspective", () => bevel.Look.Solid = new ShapeSolid { FieldOfView = 40 });
        Refused<ArgumentOutOfRangeException>("too deep", () => bevel.Look.Solid = new ShapeSolid { Depth = 5000 });
        Refused<InvalidOperationException>("letters one by one", () => letters.LetterLook.Solid = new ShapeSolid());
    }
}
