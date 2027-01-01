using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;

namespace FreeSlate.Text;

/// <summary>
/// Glyph outlines through HarfBuzz's draw API (hb_font_draw_glyph), which reads TrueType, CFF and CFF2 outlines
/// alike. HarfBuzzSharp does not wrap it, so the native functions are called directly.
/// </summary>
static class GlyphOutlines
{
    const string Library = "libHarfBuzzSharp";

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    delegate void PointFunc(IntPtr funcs, IntPtr data, IntPtr state, float x, float y, IntPtr user);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    delegate void QuadraticFunc(IntPtr funcs, IntPtr data, IntPtr state, float cx, float cy, float x, float y, IntPtr user);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    delegate void CubicFunc(IntPtr funcs, IntPtr data, IntPtr state, float c1x, float c1y, float c2x, float c2y, float x, float y, IntPtr user);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    delegate void CloseFunc(IntPtr funcs, IntPtr data, IntPtr state, IntPtr user);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_draw_funcs_create();

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_set_move_to_func(IntPtr funcs, PointFunc func, IntPtr user, IntPtr destroy);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_set_line_to_func(IntPtr funcs, PointFunc func, IntPtr user, IntPtr destroy);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_set_quadratic_to_func(IntPtr funcs, QuadraticFunc func, IntPtr user, IntPtr destroy);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_set_cubic_to_func(IntPtr funcs, CubicFunc func, IntPtr user, IntPtr destroy);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_set_close_path_func(IntPtr funcs, CloseFunc func, IntPtr user, IntPtr destroy);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_draw_funcs_make_immutable(IntPtr funcs);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_font_draw_glyph(IntPtr font, uint glyph, IntPtr funcs, IntPtr data);

    // The delegates must stay alive as long as the native draw functions may call them, i.e. forever.
    static readonly PointFunc MoveTo = (_, data, _, x, y, _) => Builder(data).Command('M', x, y);
    static readonly PointFunc LineTo = (_, data, _, x, y, _) => Builder(data).Command('L', x, y);
    static readonly QuadraticFunc QuadraticTo = (_, data, _, cx, cy, x, y, _) => Builder(data).Command('Q', cx, cy, x, y);
    static readonly CubicFunc CubicTo = (_, data, _, c1x, c1y, c2x, c2y, x, y, _) => Builder(data).Command('C', c1x, c1y, c2x, c2y, x, y);
    static readonly CloseFunc ClosePath = (_, data, _, _) => Builder(data).Close();

    static readonly Lazy<IntPtr> Funcs = new(() =>
    {
        var funcs = hb_draw_funcs_create();
        hb_draw_funcs_set_move_to_func(funcs, MoveTo, IntPtr.Zero, IntPtr.Zero);
        hb_draw_funcs_set_line_to_func(funcs, LineTo, IntPtr.Zero, IntPtr.Zero);
        hb_draw_funcs_set_quadratic_to_func(funcs, QuadraticTo, IntPtr.Zero, IntPtr.Zero);
        hb_draw_funcs_set_cubic_to_func(funcs, CubicTo, IntPtr.Zero, IntPtr.Zero);
        hb_draw_funcs_set_close_path_func(funcs, ClosePath, IntPtr.Zero, IntPtr.Zero);
        hb_draw_funcs_make_immutable(funcs);
        return funcs;
    });

    static PathBuilder Builder(IntPtr data) => (PathBuilder)GCHandle.FromIntPtr(data).Target!;

    /// <summary>The outline as SVG path data in font units with y pointing down (y negated); "" for empty glyphs.</summary>
    public static string Draw(HarfBuzzSharp.Font font, uint glyph) => Built(font, glyph).ToString();

    /// <summary>
    /// The outline as Office imitates a bold or an italic face a font does not have, both of them where asked for (measured with
    /// PowerPoint's own pictures of Lucida Sans Unicode, Gabriola and Impact at 160 pt, 3 px a point): bold moves every edge a
    /// hundredth of an em outwards, the whole as much to the right and up again, so that left edges and the baseline keep their
    /// places and strokes grow by a fiftieth, and makes the letter smaller by that fiftieth, height and width (an I of 0.72 em
    /// 0.005 em higher, a hyphen 0.018 em thicker, its bottom 0.005 em lower); italic leans it by 0.34 about the baseline.
    /// </summary>
    public static string Draw(HarfBuzzSharp.Font font, uint glyph, bool bold, bool italic, int unitsPerEm)
    {
        var builder = Built(font, glyph);
        if (bold)
            builder.Embolden(unitsPerEm * ImitatedBold);
        if (italic)
            builder.Lean(ImitatedItalic);
        return builder.ToString();
    }

    /// <summary>What an imitated bold adds to the strokes of a letter, in em, and what an imitated italic leans it by (see Draw).</summary>
    internal const double ImitatedBold = 0.02, ImitatedItalic = 0.34;

    static PathBuilder Built(HarfBuzzSharp.Font font, uint glyph)
    {
        var builder = new PathBuilder();
        var handle = GCHandle.Alloc(builder);
        try
        {
            hb_font_draw_glyph(font.Handle, glyph, Funcs.Value, GCHandle.ToIntPtr(handle));
        }
        finally
        {
            handle.Free();
        }
        return builder;
    }

    sealed class PathBuilder
    {
        readonly List<(char Command, float[] Values)> commands = [];

        public void Command(char command, params float[] values) => commands.Add((command, values));

        public void Close() => commands.Add(('Z', []));

        public void Lean(double by)
        {
            foreach (var (_, values) in commands)
            {
                for (var i = 0; i < values.Length; i += 2)
                    values[i] += (float)(by * values[i + 1]);
            }
        }

        /// <summary>
        /// Moves every corner and control point along the bisector of the edges it joins, so that these stand half
        /// <paramref name="by"/> further out (inwards in a counter, whose points go round the other way), then the whole as Draw says.
        /// </summary>
        public void Embolden(double by)
        {
            var contours = new List<List<(float[] Values, int At)>>();
            foreach (var (command, values) in commands)
            {
                if (command == 'M')
                    contours.Add([]);
                for (var i = 0; i < values.Length; i += 2)
                    contours[^1].Add((values, i));
            }
            (double X, double Y) Of((float[] Values, int At) point) => (point.Values[point.At], point.Values[point.At + 1]);
            // Which side of its edges the ink lies on: what all contours go round together, counterclockwise where it is positive.
            double area = 0;
            foreach (var contour in contours)
            {
                for (var i = 0; i < contour.Count; i++)
                {
                    var (a, b) = (Of(contour[i]), Of(contour[(i + 1) % contour.Count]));
                    area += a.X * b.Y - b.X * a.Y;
                }
            }
            var side = (area < 0 ? -1 : 1) * by / 2;
            foreach (var contour in contours)
            {
                var places = contour.Select(Of).ToArray();
                // The direction of the next edge of some length from a point on, or of the one before it.
                (double X, double Y)? Edge(int from, int step)
                {
                    for (var k = 1; k < places.Length; k++)
                    {
                        var (a, b) = (places[from], places[((from + step * k) % places.Length + places.Length) % places.Length]);
                        var (dx, dy) = ((b.X - a.X) * step, (b.Y - a.Y) * step);
                        if (Math.Sqrt(dx * dx + dy * dy) is > 1e-3 and var length)
                            return (dx / length, dy / length);
                    }
                    return null;
                }
                for (var i = 0; i < places.Length; i++)
                {
                    var (x, y) = places[i];
                    if (Edge(i, -1) is { } before && Edge(i, 1) is { } after)
                    {
                        // The outward normals of both edges; a sharp point reaches out four times as far as an edge at most.
                        var (nx, ny) = (before.Y + after.Y, -(before.X + after.X));
                        var reach = side / Math.Max(1 + before.X * after.X + before.Y * after.Y, 0.125);
                        (x, y) = (x + nx * reach, y + ny * reach);
                    }
                    var (values, at) = contour[i];
                    values[at] = (float)((x + by / 2) * (1 - ImitatedBold));
                    values[at + 1] = (float)((y + by / 2) * (1 - ImitatedBold));
                }
            }
        }

        static string Format(double v)
        {
            var rounded = Math.Round(v, 1);
            return Math.Abs(rounded - Math.Round(rounded)) < 1e-9
                ? ((long)Math.Round(rounded)).ToString(CultureInfo.InvariantCulture)
                : rounded.ToString("0.#", CultureInfo.InvariantCulture);
        }

        public override string ToString()
        {
            var sb = new StringBuilder();
            var last = '\0';
            foreach (var (command, values) in commands)
            {
                sb.Append(command != last || command is 'M' or 'Z' ? command : ' ');
                last = command;
                for (var i = 0; i < values.Length; i++)
                {
                    var v = i % 2 == 1 ? -values[i] : values[i];
                    if (i > 0 && v >= 0) sb.Append(' ');
                    sb.Append(Format(v));
                }
            }
            return sb.ToString();
        }
    }
}
