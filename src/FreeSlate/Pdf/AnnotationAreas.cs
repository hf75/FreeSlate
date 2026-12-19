using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A hit region in displayed page points. The active quadrilaterals
    /// are in perimeter order. TabIndex is independent of painting order.</summary>
    public sealed record PdfAnnotationArea(int Page, int Index, string Subtype, double Left, double Top,
        double Right, double Bottom, IReadOnlyList<double> Quadrilaterals, bool FixedSize)
    {
        public int TabIndex { get; internal set; }

        public bool Contains(double x, double y)
        {
            if (!(x >= Left && x <= Right && y >= Top && y <= Bottom)) return false;
            var q = Quadrilaterals;
            if (q.Count == 0) return true;
            for (int i = 0; i + 7 < q.Count; i += 8)
            {
                bool inside = false;
                for (int j = i, k = i+6; j < i+8; k = j, j += 2)
                {
                    if ((q[j+1] > y) != (q[k+1] > y) &&
                        x < (q[k]-q[j])*(y-q[j+1])/(q[k+1]-q[j+1])+q[j]) inside = !inside;
                }
                if (inside) return true;
            }
            return false;
        }
    }

    public sealed partial class PdfDocument
    {
        Dictionary<Dict,int>? annotationOrder;

        internal IEnumerable<int> ZoomSensitivePages()
        {
            bool conditional = currentConfig >= 0 && file.Array(layerConfigs[currentConfig].Get("AS")).Any(raw =>
                file.Dictionary(raw) is { } d && file.Name(d.Get("Event")) == "View" &&
                file.Array(d.Get("Category")).Any(c => file.Name(c) == "Zoom"));
            for (int i = 0; i < pages.Count; i++)
            {
                if (conditional || file.Array(pages[i].Page.Get("Annots")).Any(raw =>
                        file.Dictionary(raw) is { } d && (file.Name(d.Get("Subtype")) == "Text" ||
                        ((int)file.Num(d.Get("F")) & 8) != 0)))
                    yield return i + 1;
            }
        }

        /// <summary>ISO 32000, 12.5.1. Returned in original paint order, topmost last.
        /// Rebuild after a zoom, layer, or annotation visibility change.</summary>
        public IReadOnlyList<PdfAnnotationArea> AnnotationAreas(int number)
        {
            var p = Page(number);
            if (activeLayerUsage != "View") return [];
            if (p.Xfa != null) return XfaAreas(p.Xfa,number);
            if (p.Page.Get("Annots") == null) return [];
            var map = new Interpreter(file, fonts, hidden, p, _ => null) { ViewZoom = viewZoom };
            var items = file.Array(p.Page.Get("Annots"));
            var areas = new List<PdfAnnotationArea>();
            int remaining = 2_000_000;
            for (int i = 0; i < items.Length; i++)
            {
                if (--remaining < 0) throw new InvalidDataException("PDF annotation area limit.");
                if (file.Dictionary(items[i]) is { } d && map.ActiveArea(d, number, i, ref remaining) is { } area)
                    areas.Add(area);
            }
            if (areas.Count == 0) return areas;
            var tabs = file.Name(p.Page.Get("Tabs"));
            bool rtl = file.Name(file.Dictionary(file.Catalog.Get("ViewerPreferences"))?.Get("Direction")) == "R2L";
            double Across(PdfAnnotationArea a) => rtl ? -a.Right : a.Left;
            // Group annotations in overlapping horizontal (vertical) bands.
            // Use the common overlap to avoid a tall field chaining two rows.
            IEnumerable<PdfAnnotationArea> Bands(IEnumerable<PdfAnnotationArea> source, bool byColumn)
            {
                double Start(PdfAnnotationArea a) => byColumn ? Across(a) : a.Top;
                double End(PdfAnnotationArea a) => byColumn ? rtl ? -a.Left : a.Right : a.Bottom;
                double Inner(PdfAnnotationArea a) => byColumn ? a.Top : Across(a);
                var ordered = source.OrderBy(Start).ThenBy(Inner).ToArray();
                for (int i = 0; i < ordered.Length; )
                {
                    int first = i;
                    double edge = End(ordered[i++]);
                    while (i < ordered.Length && Start(ordered[i]) < edge) edge = Math.Min(edge, End(ordered[i++]));
                    foreach (var a in ordered[first..i].OrderBy(Inner)) yield return a;
                }
            }

            IEnumerable<PdfAnnotationArea> traversal = areas;
            switch (tabs)
            {
                case "S":
                    if (annotationOrder == null)
                    {
                        var order = new Dictionary<Dict,int>();
                        foreach (var (position,leaving) in WalkStructure(Tagged.Roots))
                            if (!leaving && position.Element.Target is { } target) order.TryAdd(target,order.Count);
                        annotationOrder = order;
                    }
                    traversal = areas.OrderBy(a => annotationOrder.GetValueOrDefault(file.Dictionary(items[a.Index])!, int.MaxValue));
                    break;
                case "R" or "C": traversal = Bands(areas, tabs == "C"); break;
                case "W":
                    traversal = areas.Where(a => a.Subtype == "Widget")
                        .Concat(Bands(areas.Where(a => a.Subtype != "Widget"), false));
                    break;
            }
            int tab = 0;
            foreach (var a in traversal) a.TabIndex = tab++;
            return areas;
        }

        public PdfAnnotationArea? AnnotationAt(int page, double x, double y) =>
            AnnotationAreas(page).LastOrDefault(a => a.Contains(x,y));
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        internal PdfAnnotationArea? ActiveArea(Dict d, int number, int index, ref int remaining)
        {
            var type = file.Name(d.Get("Subtype"));
            if (type is "Popup" or "PrinterMark" or "TrapNet" or "Watermark" ||
                d.Get("IRT") != null && PdfFile.IsMarkup(type) && file.Threads(page.Page).Reply(index)) return null;
            int flags = file.DisplayFlags(d,number,index);
            if ((flags & 2) != 0 || (flags & (32|256)) == 32 || (flags & 1) != 0 && !KnownAnnotation(type) ||
                (type == "Widget" ? ((int)file.Num(Inherited(d, "Ff")) & 1) != 0 : (flags & 64) != 0) ||
                !Visible(d.Get("OC")) ||
                file.Rectangle(d.Get("Rect")) is not [var x, var y, var x2, var y2] || x2 <= x || y2 <= y)
                return null;
            if (!KnownAnnotation(type) && d.Get("AP") == null && d.Get("AA") == null) return null;
            var matrix = AnnotationTransform(page.Transform, flags, type, x, y2, ViewZoom);
            var (left, top) = Device(x,y);
            var (right, bottom) = Device(x2,y2);
            if (right < left) (left,right) = (right,left);
            if (bottom < top) (top,bottom) = (bottom,top);
            if (!double.IsFinite(left+right+top+bottom)) return null;
            if (page.PresentationClip is { } clip)
            {
                left = Math.Max(left,clip.Left);
                right = Math.Min(right,clip.Right);
                top = Math.Max(top,clip.Top);
                bottom = Math.Min(bottom,clip.Bottom);
                if (right <= left || bottom <= top) return null;
            }
            List<double> shapes = [];
            (double,double) Device(double X,double Y) =>
                (matrix.A * X + matrix.C * Y + matrix.E, matrix.B * X + matrix.D * Y + matrix.F);
            void Add(Corner c)
            {
                var (u,v) = Device(c.X,c.Y);
                shapes.Add(u);
                shapes.Add(v);
            }
            if (type == "Link" && LinkQuads(d, x, y, x2, y2) is { } coords)
            {
                if ((remaining -= coords.Length) < 0) throw new InvalidDataException("PDF link region limit.");
                foreach (var q in Quads(coords, ordered:true))
                {
                    Add(q.Left); Add(q.Right); Add(q.TopRight); Add(q.TopLeft);
                }
            }
            return new(number,index,type,left,top,right,bottom,shapes.AsReadOnly(),type == "Text" || (flags & 8) != 0);
        }

        double[]? LinkQuads(Dict d, double x, double y, double x2, double y2) =>
            LinkPoints(file, d, x, y, x2, y2);

        // Table 173 (1.7), Table 176 (2.0). Use a single interpretation for
        // viewer hits, vector link regions and the rewritten annotation.
        internal static double[]? LinkPoints(PdfFile pdf, Dict d, double l, double b, double r, double t)
        {
            var raw = pdf.Array(d.Get("QuadPoints"));
            if (raw.Length == 0 || raw.Length % 8 != 0) return null;
            var coords = new double[raw.Length];
            for (int i = 0; i < coords.Length; i++)
            {
                if (pdf.Resolve(raw[i]) is not double v || !double.IsFinite(v) ||
                    (i % 2 == 0 ? v < l || v > r : v < b || v > t)) return null;
                coords[i] = v;
                if (i % 8 == 7 && !Perimeter(coords.AsSpan(i - 7, 8))) return null;
            }
            return coords;
        }

        static bool Perimeter(Span<double> p)
        {
            static double Cross(double x, double y, double a, double b) => x * b - y * a;
            static double Turn(double x, double y, double a, double b, double c, double d) =>
                Cross(a - x, b - y, c - x, d - y);
            static void Swap(Span<double> p, int i, int j)
            {
                (p[i], p[j]) = (p[j], p[i]);
                (p[i+1], p[j+1]) = (p[j+1], p[i+1]);
            }

            // Preserve simple counterclockwise polygons, including concave
            // ones. Repeated points or three aligned vertices give no unique
            // four-sided activation region, so the caller falls back to Rect.
            double a = Turn(p[0], p[1], p[2], p[3], p[4], p[5]);
            double b = Turn(p[2], p[3], p[4], p[5], p[6], p[7]);
            double c = Turn(p[4], p[5], p[6], p[7], p[0], p[1]);
            double d = Turn(p[6], p[7], p[0], p[1], p[2], p[3]);
            if (a == 0 || b == 0 || c == 0 || d == 0 ||
                !double.IsFinite(a) || !double.IsFinite(b) || !double.IsFinite(c) || !double.IsFinite(d)) return false;
            if ((a < 0) != (d < 0) && (b < 0) != (c < 0)) return false;
            if ((a < 0) != (b < 0) && (c < 0) != (d < 0))
            {
                // In common Z order each edge runs in the same direction.
                if (a < 0)
                {
                    Swap(p, 0, 4);
                    Swap(p, 2, 6);
                }
                Swap(p, 4, 6);
            }
            else if (Cross(p[4] - p[0], p[5] - p[1], p[6] - p[2], p[7] - p[3]) < 0)
            {
                // Clockwise perimeter. Keep the same first edge as the base.
                Swap(p, 0, 2);
                Swap(p, 4, 6);
            }
            return true;
        }
    }
}
