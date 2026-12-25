using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Shapes that lie on a chart.
    sealed partial class SheetArt
    {
        /// <summary>Whether the drawing is that of a chart, which holds no charts of its own.</summary>
        bool onChart;

        /// <summary>
        /// The shapes that lie on a chart (c:userShapes): a drawing of its own among the chart's records, whose shapes stand in
        /// parts of the chart, 4,000 across and as many down ([MS-XLS] 2.5.191 OfficeArtClientAnchorChart), without the four points
        /// at each side of it (measured from four charts of Excel's). A shape whose size is said in lengths gets the parts these
        /// are of the chart as it is.
        /// </summary>
        /// <param name="chart">The chart's part.</param>
        /// <param name="space">The root of its markup.</param>
        /// <param name="width">How wide the chart is, in points.</param>
        /// <param name="height">How high.</param>
        public void OnChart(string chart, XElement space, double width, double height)
        {
            const int Usual = 0x6011;
            const double Parts = 4000, Point = 12_700, Far = 100, Margin = 4;
            if (RelationshipId(Child(space, "userShapes")) is not { } id || owner.book.Package.Relationship(chart, id) is not { External: false } relationship || !owner.Exists(relationship.Target)
                || owner.Markup(relationship.Target) is not { } root)
                return;
            (part, onChart) = (relationship.Target, true);
            Choose(root);
            foreach (var anchor in root.Elements())
            {
                if (anchor.Name.LocalName is not ("relSizeAnchor" or "absSizeAnchor") || Full || anchor.Elements().FirstOrDefault(IsObjectElement) is not { } element)
                    continue;
                static double Part(XElement? place, string name) =>
                    double.TryParse(Child(place, name)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? Math.Clamp(value, -Far, Far) : 0;
                var (from, to, size) = (Child(anchor, "from"), Child(anchor, "to"), Child(anchor, "ext"));
                var (left, top) = (Part(from, "x"), Part(from, "y"));
                var (right, bottom) = to != null ? (Part(to, "x"), Part(to, "y"))
                    : (left + Math.Clamp(Number(size, "cx") ?? 0, 0, 1e9) / Point / Math.Max(1, width), top + Math.Clamp(Number(size, "cy") ?? 0, 0, 1e9) / Point / Math.Max(1, height));
                static int Whole(double value, double size) => (int)Math.Round((value * size - Margin) / Math.Max(1, size - 2 * Margin) * Parts, MidpointRounding.AwayFromZero);
                var spot = Spot.OnChart(to != null ? 0 : 2, Whole(left, width), Whole(top, height), Whole(right, width), Whole(bottom, height));
                Object(element, new Stand(spot, Math.Max(0, right - left) * width * Point, Math.Max(0, bottom - top) * height * Point, anchor, new(spot.Left, 0, spot.Top, 0, spot.Right, 0, spot.Bottom, 0), Usual));
            }
        }
    }
}
