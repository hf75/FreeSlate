using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

// ISO 32000-1, 12.5.6. Synthesize only when the annotation has no usable normal appearance.
sealed partial class Interpreter
{
    readonly record struct Corner(double X, double Y)
    {
        public override string ToString() => $"{N(X)} {N(Y)}";
        public static Corner operator +(Corner a, Corner b) => new(a.X + b.X, a.Y + b.Y);
        public static Corner operator -(Corner a, Corner b) => new(a.X - b.X, a.Y - b.Y);
        public static Corner operator *(Corner a, double v) => new(a.X * v, a.Y * v);
        public double Length => Math.Sqrt(X * X + Y * Y);
    }

    readonly record struct Quad(Corner Left, Corner Right, Corner TopRight, Corner TopLeft)
    {
        public string Path => $"M{Left}L{Right}L{TopRight}L{TopLeft}Z";
    }

    static IEnumerable<Quad> Quads(double[] values, bool ordered = false)
    {
        // Both the original counterclockwise order and the widely used Z order occur.
        for (int i = 0; i + 7 < values.Length; i += 8)
        {
            Corner At(int j) => new(values[j], values[j + 1]);
            var a = At(i);
            var b = At(i + 2);
            var c = At(i + 4);
            var d = At(i + 6);
            bool z = !ordered && (b.X - a.X) * (d.Y - a.Y) < (b.Y - a.Y) * (d.X - a.X);
            yield return z ? new(c, d, b, a) : new(a, b, c, d);
        }
    }

    static string Oval(double x, double y, double w, double h)
    {
        string radius = $"{N(w / 2)} {N(h / 2)} 0 1 1 ";
        return $"M{N(x)} {N(y + h / 2)}a{radius}{N(w)} 0a{radius}{N(-w)} 0Z";
    }

    uint? AnnotationColor(object? value, uint? fallback = null)
    {
        if (file.Resolve(value) is not object?[] components) return fallback;
        return components.Length switch
        {
            1 => Color("DeviceGray", file.Numbers(components)),
            3 => Color("DeviceRGB", file.Numbers(components)),
            4 => Color("DeviceCMYK", file.Numbers(components)),
            _ => null
        };
    }

    VectorPen? Border(Dict d, uint? color)
    {
        if (color == null) return null;
        var style = file.Dictionary(d.Get("BS"));
        var border = file.Array(d.Get("Border"));
        double width = file.Num(style == null ? border.ElementAtOrDefault(2) : style.Get("W"), 1);
        if (width <= 0) return null;
        double[] dash = [];
        if (style == null) dash = file.Numbers(border.ElementAtOrDefault(3));
        else if (file.Name(style.Get("S")) == "D")
            dash = file.Resolve(style.Get("D")) is { } pattern ? file.Numbers(pattern) : [3];
        if (dash.Any(n => n < 0) || !dash.Any(n => n > 0)) dash = [];
        else if (dash.Length % 2 == 1) dash = [.. dash, .. dash];
        return new(color.Value, width, 0, 0, 10, dash, 0);
    }

    void DecorateLine(State s, string style, Corner tip, Corner neighbor, VectorPen pen, uint? interior)
    {
        var v = neighbor - tip;
        if (style is "" or "None" || v.Length == 0) return;
        var u = v * (Math.Max(3, pen.Width * 3) / v.Length);
        if (style is "ROpenArrow" or "RClosedArrow") u *= -1;
        var p = new Corner(-u.Y, u.X);
        var path = style switch
        {
            "OpenArrow" or "ROpenArrow" => $"M{tip + u * 2 + p}L{tip}L{tip + u * 2 - p}",
            "ClosedArrow" or "RClosedArrow" => $"M{tip + u * 2 + p}L{tip}L{tip + u * 2 - p}Z",
            "Butt" => $"M{tip + p}L{tip - p}",
            "Slash" => $"M{tip + p + u * .58}L{tip - p - u * .58}",
            "Diamond" => $"M{tip - u}L{tip + p}L{tip + u}L{tip - p}Z",
            "Square" => $"M{tip - u - p}L{tip + u - p}L{tip + u + p}L{tip - u + p}Z",
            "Circle" => Oval(tip.X - u.Length, tip.Y - u.Length, u.Length * 2, u.Length * 2),
            _ => ""
        };
        if (path.Length > 0) Emit(s, new VectorPath(new(path, s.Ctm), path.EndsWith('Z') ? interior : null, pen with { Dash = [] }));
    }

    void AnnotationLine(State s, Dict d, double[] points, VectorPen? pen, uint? interior, bool closed)
    {
        if (points.Length < 4 || points.Length % 2 != 0) return;
        string path = "M" + string.Join(" ", points.Select(N)) + (closed ? "Z" : "");
        if (closed && CloudStep(d) is > 0 and var step)
        {
            if (points.Length > 131072) throw new InvalidDataException("PDF cloudy polygon limit.");
            var vertices = new Corner[points.Length / 2];
            for (int i = 0; i < vertices.Length; i++) vertices[i] = new(points[i * 2], points[i * 2 + 1]);
            path = CloudOutline(vertices, step);
        }
        Emit(s, new VectorPath(new(path, s.Ctm), closed ? interior : null, pen));
        if (closed || pen == null) return;
        var ends = file.Array(d.Get("LE"));
        // A run of equal vertices has no direction. Orient an endpoint
        // decoration along the first nonzero segment, as for a Path.
        int head = 2, tail = points.Length - 4;
        while (head < points.Length && points[head] == points[0] && points[head+1] == points[1]) head += 2;
        if (head == points.Length) return;
        while (tail > 0 && points[tail] == points[^2] && points[tail+1] == points[^1]) tail -= 2;
        DecorateLine(s, file.Name(ends.ElementAtOrDefault(0), file.Name(d.Get("LE"))),
            new(points[0], points[1]), new(points[head], points[head+1]), pen, interior);
        DecorateLine(s, file.Name(ends.ElementAtOrDefault(1)),
            new(points[^2], points[^1]), new(points[tail], points[tail+1]), pen, interior);
    }

    // 12.5.6.7. With LL the coordinates in L refer to the measurement
    // endpoints. The dimension line is offset along their common normal.
    void DimensionLine(State s, Dict d, VectorPen? pen, uint? interior, uint? captionColor)
    {
        if (file.Numbers(d.Get("L")) is not [var x1, var y1, var x2, var y2]) return;
        var a = new Corner(x1, y1);
        var b = new Corner(x2, y2);
        var delta = b - a;
        double length = delta.Length;
        if (!(length > 0)) return;
        var direction = delta * (1 / length);
        var normal = new Corner(-direction.Y, direction.X);
        double leader = file.Num(d.Get("LL"));
        if (leader != 0)
        {
            double offset = Math.Max(0, file.Num(d.Get("LLO")));
            double extension = Math.Max(0, file.Num(d.Get("LLE")));
            var side = normal * Math.Sign(leader);
            if (pen != null) foreach (var endpoint in new[] { a, b })
            {
                var start = endpoint + side * offset;
                var finish = start + side * (Math.Abs(leader) + extension);
                Emit(s, new VectorPath(new($"M{start}L{finish}", s.Ctm), null, pen));
            }
            a += side * (Math.Abs(leader) + offset);
            b += side * (Math.Abs(leader) + offset);
        }
        if (file.Resolve(d.Get("Cap")) is not true || captionColor==null)
        {
            if (pen != null) AnnotationLine(s, d, [a.X, a.Y, b.X, b.Y], pen, interior, false);
            return;
        }
        var co = file.Numbers(d.Get("CO"));
        bool top = file.Name(d.Get("CP")) == "Top";
        double cx = length / 2 + co.ElementAtOrDefault(0);
        double cy = co.ElementAtOrDefault(1) + (top ? 7 + (pen?.Width ?? 0) / 2 : 0);
        var axis = new Matrix(direction.X, direction.Y, normal.X, normal.Y, a.X, a.Y);
        void Stroke(double textWidth)
        {
            if (pen==null) return;
            double gap = textWidth > 0 && Math.Abs(cy) < 6 + pen.Width / 2 ? textWidth / 2 + 2 : 0;
            double left = Math.Clamp(cx - gap, 0, length), right = Math.Clamp(cx + gap, 0, length);
            string path = right == left ? $"M{a}L{b}" :
                $"M{a}L{a + direction * left}M{a + direction * right}L{b}";
            Emit(s, new VectorPath(new(path, s.Ctm), null, pen));
            var ends = file.Array(d.Get("LE"));
            DecorateLine(s, file.Name(ends.ElementAtOrDefault(0)), a, b, pen, interior);
            DecorateLine(s, file.Name(ends.ElementAtOrDefault(1)), b, a, pen, interior);
        }
        var caption = new LabelStyle(page.Resources, LabelFont("Helvetica"), 1) { Color = captionColor.Value };
        DrawTextBox(s with { Ctm = s.Ctm.Then(axis) }, caption, file.Text(d.Get("Contents")),
            cx - length / 2, cy - 6, length, 12, rich: d.Get("RC"), beforeCaption: Stroke);
    }

    bool PathSegment(object?[] coordinates, bool first) =>
        (coordinates.Length == 2 || !first && coordinates.Length == 6) &&
        coordinates.All(c => file.Resolve(c) is double);

    // 12.5.6.9 and 12.5.6.13, correction #444. Path supersedes the
    // legacy coordinate arrays for polygons, polylines and ink.
    void AnnotationPath(State s, Dict d, string type, VectorPen? pen, uint? interior)
    {
        var commands = file.Array(d.Get("Path"));
        var path = new StringBuilder();
        Corner start = default, first = default, previous = default, end = default;
        for (int i = 0; i < commands.Length; i++)
        {
            if (++operations > 8_000_000) throw new InvalidDataException("PDF annotation operation limit.");
            var segment = file.Array(commands[i]);
            if (!PathSegment(segment, i == 0))
            {
                file.Warnings.Add("Invalid annotation Path");
                return;
            }
            path.Append(i == 0 ? 'M' : segment.Length == 2 ? 'L' : 'C');
            for (int j = 0; j < segment.Length; j += 2)
            {
                var point = new Corner(file.Num(segment[j]), file.Num(segment[j + 1]));
                if (j != 0) path.Append(' ');
                path.Append(point);
                if (i == 0) start = first = point;
                else if (first == start) first = point;
                if (point != end) previous = end;
                end = point;
            }
        }
        if (commands.Length == 0) return;
        if (type == "Polygon") path.Append('Z');
        if (type == "Ink" && pen != null) pen = pen with { Cap = 1, Join = 1 };
        var contour = type == "Polygon" && CloudStep(d) is > 0 and var step
            ? CloudCurve(commands, step) : path.ToString();
        Emit(s, new VectorPath(new(contour, s.Ctm), type == "Polygon" ? interior : null, pen));
        if (type != "PolyLine" || pen == null || commands.Length == 1) return;
        var ends = file.Array(d.Get("LE"));
        DecorateLine(s, file.Name(ends.ElementAtOrDefault(0)), start, first, pen, interior);
        DecorateLine(s, file.Name(ends.ElementAtOrDefault(1)), end, previous, pen, interior);
    }

    void TextMarkup(State s, string type, double[] coords, uint color)
    {
        foreach (var q in Quads(coords))
        {
            if (type == "Highlight")
            {
                Emit(s, new VectorPath(new(q.Path, s.Ctm), color));
                continue;
            }
            var up = q.TopLeft - q.Left;
            var rightUp = q.TopRight - q.Right;
            double height = (up.Length + rightUp.Length) / 2, level = type == "StrikeOut" ? .5 : .08;
            var a = q.Left + up * level;
            var b = q.Right + rightUp * level;
            double width = Math.Max(.5, height / 15);
            string path = $"M{a}L{b}";
            if (type == "Squiggly" && height > 0)
            {
                int count = (int)Math.Clamp(Math.Ceiling((b - a).Length / (width * 3)), 1, 8192);
                var zig = new StringBuilder($"M{a}");
                for (int i = 1; i <= count * 2; i++)
                {
                    if (++operations > 8_000_000) throw new InvalidDataException("PDF annotation operation limit.");
                    var p = a + (b - a) * (i / (2.0 * count));
                    zig.Append('L').Append(i % 2 == 1 ? p + up * .10 : p);
                }
                path = zig.ToString();
            }
            Emit(s, new VectorPath(new(path, s.Ctm), null, new(color, width, 0, 1, 10, [], 0)));
        }
    }

    void Markup(Dict d, State s, string type, double x, double y, double w, double h)
    {
        const uint black = 0xff000000, yellow = 0xffffff00;
        uint? color = AnnotationColor(d.Get("C"), type switch
        {
            "Highlight" or "Text" or "FileAttachment" => yellow,
            "Sound" => 0xffc7d7e8,
            "Link" or "FreeText" => null,
            "Stamp" or "Redact" => 0xffcc0000,
            _ => black
        });
        var interior = AnnotationColor(d.Get("IC"));
        var captionColor = color;
        double strokeAlpha = 1;
        double opacity = Math.Clamp(file.Num(d.Get("CA"), 1), 0, 1);
        double fillAlpha = Math.Clamp(file.Num(d.Get("ca"), opacity), 0, 1);
        if (d.Get("BM") is { } blend)
        {
            s = s with { };
            Extended(s, new() { ["BM"] = blend }, page.Resources);
        }
        else if (type == "Highlight") s = s with { Blend = "multiply" };
        if (opacity != 1 || fillAlpha != 1 || s.Blend != "normal")
        {
            var layer = new VectorGroup([], Opacity: Math.Max(opacity, fillAlpha));
            if (layer.Opacity == 0) return;
            Emit(s, layer);
            strokeAlpha = opacity / layer.Opacity;
            s = s with { Output = layer.Children, Blend = "normal", FillAlpha = fillAlpha / layer.Opacity, StrokeAlpha = strokeAlpha };
            if (interior.HasValue) interior = Alpha(interior.Value, s.FillAlpha);
            if (color.HasValue) color = Alpha(color.Value, (type is "Highlight" or "FreeText" ? fillAlpha : opacity) / layer.Opacity);
        }
        var pen = Border(d, color);
        // 12.5.4. Cloud lobes and sharp joins can reach outside the
        // inset geometry. RD reserves space within the original Rect.
        if (type is "Square" or "Circle" or "FreeText" or "Polygon" && CloudStep(d) > 0)
            s = Clip(s, [new(Rect(x,y,w,h), s.Ctm)]);
        double outerTop = y + h;
        if (type is "FreeText" or "Square" or "Circle" or "Caret" &&
            file.Numbers(d.Get("RD")) is [var left, var top, var right, var bottom] &&
            left >= 0 && right >= 0 && top >= 0 && bottom >= 0 && left + right < w && top + bottom < h)
        {
            x += left; y += bottom; w -= left + right; h -= top + bottom;
        }
        switch (type)
        {
            case "Highlight" or "Underline" or "StrikeOut" or "Squiggly":
                var coords = file.Numbers(d.Get("QuadPoints"));
                if (coords.Length < 8) coords = [x, y, x + w, y, x + w, y + h, x, y + h];
                if (color.HasValue) TextMarkup(s, type, coords, color.Value);
                break;
            // The Path override was introduced in 2.0. In older editions
            // prefer the defined coordinates if both are present. A damaged
            // file that supplies only the newer form can still be displayed.
            case "Ink" or "PolyLine" or "Polygon" when file.Resolve(d.Get("Path")) != null &&
                (file.Version == "2.0" || file.Resolve(d.Get(type == "Ink" ? "InkList" : "Vertices")) == null):
                AnnotationPath(s, d, type, pen, interior);
                break;
            case "Ink":
                if (pen == null) break;
                foreach (var stroke in file.Array(d.Get("InkList")))
                {
                    var points = file.Numbers(stroke);
                    if (points.Length == 2) points = [.. points, .. points];
                    if (points.Length >= 4 && points.Length % 2 == 0)
                        Emit(s, new VectorPath(new("M" + string.Join(" ", points.Select(N)), s.Ctm), null, pen with { Cap = 1, Join = 1 }));
                }
                break;
            case "Line":
                DimensionLine(s, d, pen, interior, captionColor);
                break;
            case "PolyLine" or "Polygon":
                AnnotationLine(s, d, file.Numbers(d.Get("Vertices")), pen, interior, type == "Polygon");
                break;
            case "FreeText":
                var style = AppearanceStyle(d, null);
                pen = Border(d, Alpha(style.Color,strokeAlpha));
                // CL has meaning only for an explicitly identified callout.
                if (file.Name(d.Get("IT")) == "FreeTextCallout")
                    AnnotationLine(s, d, file.Numbers(d.Get("CL")), pen, color, false);
                DrawFrame(s, d, x, y, w, h, color, pen);
                var box = LocalBox(s, x, y, ref w, ref h, (int)file.Num(d.Get("Rotate")));
                double pad = pen?.Width ?? 0;
                DrawTextBox(box, style, file.Text(d.Get("Contents")), pad, pad, w - 2 * pad, h - 2 * pad,
                    multiline: true, rich: d.Get("RC"), css: file.Text(d.Get("DS")));
                break;
            case "Square" or "Circle" or "Link":
                DrawFrame(s, d, x, y, w, h, interior, pen, type == "Circle");
                break;
            case "Caret":
                Caret(s, d, color, x, y, w, h, outerTop);
                break;
            case "Redact":
                // This is the pending mark only. A preview must not suggest the underlying content was removed.
                var regions = file.Numbers(d.Get("QuadPoints"));
                if (regions.Length >= 8 && regions.Length % 8 == 0)
                    foreach (var region in Quads(regions)) Emit(s, new VectorPath(new(region.Path, s.Ctm), null, pen));
                else DrawFrame(s, d, x, y, w, h, null, pen);
                break;
            case "Stamp":
                DrawFrame(s, d, x, y, w, h, null, pen);
                DrawTextBox(s, AppearanceStyle(d, null) with { Color = color ?? black, Align = 1 },
                    StampLabel(file.Name(d.Get("Name"), "Draft")), x + 2, y + 2, w - 4, h - 4);
                break;
            case "Text" or "FileAttachment" or "Sound":
                AnnotationIcon(s, type, file.Name(d.Get("Name")), color, x, y, w, h);
                break;
            default:
                if (((int)file.Num(d.Get("F")) & 1) == 0) file.Warnings.Add($"No appearance for /{type}");
                break;
        }
    }

    void DrawFrame(State s, Dict d, double x, double y, double w, double h, uint? fill, VectorPen? pen, bool ellipse = false)
    {
        if (pen == null && fill == null) return;
        var style = file.Name(file.Dictionary(d.Get("BS"))?.Get("S"));
        // Once opposite strokes meet, further thickness cannot cover
        // more of the interior. Keep the centre line non-degenerate.
        double limit = style == "U" ? h : Math.Min(w,h) / 2;
        if (pen != null && pen.Width > limit) pen = pen with { Width = limit };
        double line = pen?.Width ?? 0, shift = line / 2;
        if (style == "U" && pen != null)
        {
            if (fill.HasValue) Emit(s, new VectorPath(new(Rect(x, y, w, h), s.Ctm), fill));
            Emit(s, new VectorPath(new($"M{N(x)} {N(y + shift)}h{N(w)}", s.Ctm), null, pen));
        }
        else
        {
            var path = FrameOutline(d, x + shift, y + shift, w - line, h - line, ellipse);
            Emit(s, new VectorPath(new(path, s.Ctm), fill, pen));
        }
        if (style is "B" or "I" && !ellipse && line > 0 && w > line * 4 && h > line * 4)
        {
            var top = $"M{N(x + line)} {N(y + line)}v{N(h - 2 * line)}h{N(w - 2 * line)}l{N(-line)} {N(-line)}h{N(4 * line - w)}v{N(4 * line - h)}Z";
            var reflected = s.Ctm.Then(Matrix.Translate(2 * x + w, 2 * y + h)).Then(Matrix.Scale(-1, -1));
            Emit(s, new VectorPath(new(top, s.Ctm), style == "B" ? 0xffffffff : 0xff808080));
            Emit(s, new VectorPath(new(top, reflected), style == "I" ? 0xffffffff : 0xff808080));
        }
    }
}
