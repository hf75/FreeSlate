using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Charts among the objects.
    sealed partial class SheetArt
    {
        /// <summary>
        /// A chart: a shape that says little of itself (the chart has its own frame), behind whose record stands the chart's
        /// stream. It is one pixel larger there than its place, as Excel counts it.
        /// </summary>
        void ChartOf(XElement element, string chart, in Stand stand)
        {
            const int Host = 201, Kind = 5, OwnColors = 0x2000;
            const double PixelSize = 9_525, Points = 0.75;
            if (owner.Markup(chart) is not { } space)
                return;
            static double Size(double length) => (Math.Round(length / PixelSize) + 1) * Points;
            var records = new SheetRecords(owner, sheet, index).Embedded(chart, space, Size(stand.Width), Size(stand.Height));
            var id = NewShape();
            var properties = new ShapeProperties();
            var locks = Child(Child(element.Elements().FirstOrDefault(), "cNvGraphicFramePr"), "graphicFrameLocks");
            properties.Marks(Protection, locks != null ? 0x01E5_0104u : 0x0104_0104u);
            properties.Marks(TextMarks, 0x0008_0008).Set(0x181, 0x0800_004E).Marks(FillMarks, 0x0010_0010);
            var facts = Facts(element);
            var macro = Text(element, "macro");
            Named(properties, facts, macro, stand, null);
            Remember(facts, id);
            Add(id, Host, Typed, properties, stand.Spot, [.. Known(Kind, FlagsOf(element, stand) & ~OwnColors, o => Macro(o, macro)), .. records]);
        }
    }
}
