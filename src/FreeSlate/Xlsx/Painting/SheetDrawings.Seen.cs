using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Painting;

/// <summary>How far objects are seen on paper, which counts for the cells Excel prints (see Printing.SheetPrint.Reached).</summary>
sealed partial class SheetDrawings
{
    SvgPaint? measure;

    /// <summary>
    /// What an object whose box on paper begins at 0, 0 covers there, in points: its outline as it is turned, a triangle's corners and an ellipse's sides and not those of its box; round it half the
    /// width of its line, or as much as the line's heads are long; a shadow with all its blur, a glow, and a reflection whole, however soon it fades. So Excel 16 counts them (measured with
    /// 280 shapes, turned and not, the width of a line to the tenth of a point).
    /// </summary>
    public (double Left, double Top, double Right, double Bottom) Seen(Anchor anchor, double width, double height)
    {
        if (anchor.Kept != null || anchor.Shape.Name.LocalName is not ("sp" or "cxnSp" or "pic" or "grpSp"))
            return (0, 0, width, height);
        var renderer = Renderer(measure ??= new SvgPaint());
        var frame = ObjectFrame.In((0, 0, width, height), ObjectFrame.Of(anchor.Shape).Turn, false, false);
        var (left, top, right, bottom) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        Take(AsSlide(anchor.Shape, frame.X, frame.Y, frame.Width, frame.Height), SlideRenderer.OnPage);
        return right < left ? (0, 0, width, height) : (left * 0.75, top * 0.75, right * 0.75, bottom * 0.75);

        void Take(XElement shape, SlideRenderer.Placement place)
        {
            if (SlideRenderer.Unseen(shape))
                return;
            if (shape.Name.LocalName == "grpSp")
            {
                var inside = renderer.Inside(shape, part, place);
                foreach (var member in SlideRenderer.Members(shape))
                    Take(member, inside);
                return;
            }
            if (shape.Name.LocalName is not ("sp" or "cxnSp" or "pic"))
            {
                if (SlideRenderer.FramePlace(shape, place) is var (box, _, _))
                    Count([(Units.ToPx(box.X), Units.ToPx(box.Y)), (Units.ToPx(box.X + box.W), Units.ToPx(box.Y + box.H))], 0);
                return;
            }
            if (renderer.Look(shape, part, place, held: false) is not { } look)
                return;
            var (wide, high) = (Units.ToPx(look.Box.W), Units.ToPx(look.Box.H));
            var onPage = Matrix.Translate(Units.ToPx(look.Box.X) + wide / 2, Units.ToPx(look.Box.Y) + high / 2).Then(Matrix.Rotate(look.Turn)).Then(Matrix.Scale(look.Mirrored ? -1 : 1, 1))
                .Then(Matrix.Translate(-wide / 2, -high / 2));
            var points = look.Drawn.Paths.SelectMany(p => CompoundLines.Flatten(p.Segments)).SelectMany(f => f.Points).ToList();
            if (points.Count == 0)
                points = [(0, 0), (wide, 0), (wide, high), (0, high)];
            var line = look.Outline is { Visible: true } outline ? Math.Max(Units.ToPx(outline.WidthEmu) / 2, Math.Max(LineEnds.Reach(outline.Head, Units.ToPx(outline.WidthEmu)), LineEnds.Reach(outline.Tail, Units.ToPx(outline.WidthEmu)))) : 0;
            Count(points.Select(onPage.Map), line);
            if (look.Effects is not { HasElements: true } effects)
                return;
            var extent = new SvgEffects.Extent(points, line);
            var reached = SvgEffects.Reached(effects, extent, onPage);
            Count(reached.Select(onPage.Map), 0);
            if (SvgEffects.Mirrored(effects, extent, onPage, reached: reached) is var (reflection, _))
                Count(reached.Select(reflection.Transform.Map).Select(onPage.Map), 0);
        }

        void Count(IEnumerable<(double X, double Y)> points, double around)
        {
            foreach (var (x, y) in points)
                (left, top, right, bottom) = (Math.Min(left, x - around), Math.Min(top, y - around), Math.Max(right, x + around), Math.Max(bottom, y + around));
        }
    }
}
