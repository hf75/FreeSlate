using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The outline of a shape as a path of its own (<c>a:custGeom</c>): of a freeform, whose points stand in the file
/// ([MS-ODRAW] 2.3.6), and of the forms of Office Art that DrawingML has otherwise or not at all.
/// </summary>
sealed class ArtPath
{
    /// <summary>The most points a path may have.</summary>
    const int Most = 1 << 16;

    /// <summary>How far the handles of a quarter of a circle are from its ends, as a part of the radius: 4/3 (√2 − 1).</summary>
    const double Quarter = 0.5522847498;

    readonly StringBuilder paths = new();
    readonly StringBuilder guides = new();
    readonly StringBuilder sites = new();
    readonly double width, height;
    StringBuilder? figure;
    bool filled = true, stroked = true;
    (double X, double Y) at;
    int points;

    ArtPath(double width, double height) => (this.width, this.height) = (width, height);

    /// <summary>The number of the form of an arc, and what is done with its points where they were moved: the line from one to the other along the ellipse, and the field without a line.</summary>
    public const int Arch = 19;
    static readonly int[] ArchSteps = [0xAA00, 0xA604, 0x8000, 0xAB00, 0xA604, 0x0001, 0x6001, 0x8000];

    /// <summary>
    /// The nine points of an arc whose ends were moved, which Excel writes without saying what they are: the corners of its ellipse, where it begins and where it ends, all that a second time, and the
    /// middle; null for another shape.
    /// </summary>
    public static (double X, double Y)[]? Moved(int form, ArtProperties properties) =>
        form == Arch && properties.Data(0x146) == null && Points(properties.Data(0x145), properties[0x140] ?? 0, properties[0x141] ?? 0) is { Length: 9 } points ? points : null;

    /// <summary>The outline of a freeform; a rectangle where the shape has no points.</summary>
    /// <param name="form">The shape's form, whose points say what they are.</param>
    public static string Of(ArtProperties properties, int form = 0)
    {
        int left = properties[0x140] ?? 0, top = properties[0x141] ?? 0, right = properties[0x142] ?? 21600, bottom = properties[0x143] ?? 21600;
        var path = new ArtPath(Math.Max((double)right - left, 0), Math.Max((double)bottom - top, 0));
        var corners = Points(properties.Data(0x145), left, top);
        if (corners.Length == 0)
            return "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
        path.Follow(corners, properties[0x144] ?? 1, Moved(form, properties) != null ? ArchSteps : Numbers(properties.Data(0x146)));
        return path.Markup();
    }

    static (double, double)[] Points(byte[]? data, int left, int top)
    {
        if (data is not { Length: >= 6 })
            return [];
        int count = BinaryPrimitives.ReadUInt16LittleEndian(data), size = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(4));
        // Points of two short numbers say so by a size of -16.
        var small = size is 0xFFF0 or 4;
        size = small ? 4 : 8;
        count = Math.Min(count, (data.Length - 6) / size);
        var result = new (double, double)[count];
        for (var i = 0; i < count; i++)
        {
            var place = data.AsSpan(6 + i * size);
            result[i] = small
                ? (BinaryPrimitives.ReadInt16LittleEndian(place) - (double)left, BinaryPrimitives.ReadInt16LittleEndian(place[2..]) - (double)top)
                : (BinaryPrimitives.ReadInt32LittleEndian(place) - (double)left, BinaryPrimitives.ReadInt32LittleEndian(place[4..]) - (double)top);
        }
        return result;
    }

    static int[] Numbers(byte[]? data)
    {
        if (data is not { Length: >= 6 })
            return [];
        var result = new int[Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(data), (data.Length - 6) / 2)];
        for (var i = 0; i < result.Length; i++)
            result[i] = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(6 + i * 2));
        return result;
    }

    /// <summary>Follows points as the kind of the path says: 0 lines, 1 lines back to the start, 2 and 3 curves, 4 as a list of steps tells.</summary>
    void Follow((double X, double Y)[] corners, int kind, int[] steps)
    {
        var next = 0;
        bool More(int count) => next + count <= corners.Length;
        if (kind != 4 || steps.Length == 0)
        {
            foreach (var corner in corners)
                Site(corner);
            Move(corners[next++]);
            if (kind is 2 or 3)
            {
                for (; More(3); next += 3)
                    Curve(corners[next], corners[next + 1], corners[next + 2]);
            }
            else
            {
                while (More(1))
                    Line(corners[next++]);
            }
            if (kind is 1 or 3)
                Close();
            return;
        }
        foreach (var step in steps)
        {
            var count = step & 0x1FFF;
            switch (step >> 13)
            {
                case 0:
                    for (var i = 0; i < Math.Max(count, 1) && More(1); i++)
                    {
                        Site(corners[next]);
                        Line(corners[next++]);
                    }
                    break;
                case 1:
                    for (var i = 0; i < Math.Max(count, 1) && More(3); i++, next += 3)
                    {
                        Curve(corners[next], corners[next + 1], corners[next + 2]);
                        Site(corners[next + 2]);
                    }
                    break;
                case 2 when More(1):
                    Site(corners[next]);
                    Move(corners[next++]);
                    break;
                case 3:
                    Close();
                    break;
                case 4:
                    End();
                    break;
                case 5:
                    Escape(step >> 8 & 0x1F, step & 0xFF);
                    break;
            }
        }

        // The steps that are neither lines nor curves: arcs by their ellipse, quarters of ellipses, and how the figure is drawn.
        void Escape(int code, int count)
        {
            switch (code)
            {
                case 1 or 2:
                    for (var i = 0; i + 3 <= count && More(3); i += 3, next += 3)
                    {
                        var (from, sweep) = (corners[next + 2].X / 65536, corners[next + 2].Y / 65536);
                        Arc(corners[next], corners[next + 1].X, corners[next + 1].Y, from, sweep, code == 2);
                    }
                    break;
                case >= 3 and <= 6:
                    for (var i = 0; i + 4 <= count && More(4); i += 4, next += 4)
                    {
                        var (first, second) = (corners[next], corners[next + 1]);
                        var center = (X: (first.X + second.X) / 2, Y: (first.Y + second.Y) / 2);
                        var (across, down) = (Math.Abs(second.X - first.X) / 2, Math.Abs(second.Y - first.Y) / 2);
                        if (across == 0 || down == 0)
                            continue;
                        double Angle((double X, double Y) corner) => Math.Atan2((corner.Y - center.Y) / down, (corner.X - center.X) / across) * 180 / Math.PI;
                        var (from, to) = (Angle(corners[next + 2]), Angle(corners[next + 3]));
                        var sweep = to - from;
                        if (code >= 5)
                            sweep = sweep <= 0 ? sweep + 360 : sweep;
                        else
                            sweep = sweep >= 0 ? sweep - 360 : sweep;
                        Arc(center, across, down, from, sweep, code is 4 or 6);
                    }
                    break;
                case 7 or 8:
                    for (var i = 0; i < count && More(1); i++)
                    {
                        var to = corners[next++];
                        var (dx, dy) = ((to.X - at.X) * Quarter, (to.Y - at.Y) * Quarter);
                        if (code == 7)
                            Curve((at.X + dx, at.Y), (to.X, to.Y - dy), to);
                        else
                            Curve((at.X, at.Y + dy), (to.X - dx, to.Y), to);
                        Site(to);
                    }
                    break;
                case 9:
                    for (var i = 0; i + 2 <= count && More(2); i += 2, next += 2)
                    {
                        var (middle, to) = (corners[next], corners[next + 1]);
                        Curve((at.X + (middle.X - at.X) * 2 / 3, at.Y + (middle.Y - at.Y) * 2 / 3), (to.X + (middle.X - to.X) * 2 / 3, to.Y + (middle.Y - to.Y) * 2 / 3), to);
                    }
                    break;
                case 10:
                    filled = false;
                    break;
                case 11:
                    stroked = false;
                    break;
            }
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The parts of a path

    void Site((double X, double Y) corner)
    {
        if (points++ > Most)
            return;
        var number = guides.Length == 0 ? 0 : site;
        site = number + 2;
        guides.Append("<a:gd name=\"T").Append(number).Append("\" fmla=\"*/ ").Append(Whole(corner.X)).Append(" w ").Append(Whole(width)).Append("\"/><a:gd name=\"T")
            .Append(number + 1).Append("\" fmla=\"*/ ").Append(Whole(corner.Y)).Append(" h ").Append(Whole(height)).Append("\"/>");
        sites.Append("<a:cxn ang=\"0\"><a:pos x=\"T").Append(number).Append("\" y=\"T").Append(number + 1).Append("\"/></a:cxn>");
    }

    int site;

    static string Whole(double value) => ((long)Math.Round(Math.Clamp(value, int.MinValue, int.MaxValue), MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);

    void Point((double X, double Y) corner) =>
        figure!.Append("<a:pt x=\"").Append(Whole(corner.X)).Append("\" y=\"").Append(Whole(corner.Y)).Append("\"/>");

    void Move((double, double) to)
    {
        figure ??= new StringBuilder();
        figure.Append("<a:moveTo>");
        Point(at = to);
        figure.Append("</a:moveTo>");
    }

    void Line((double, double) to)
    {
        if (figure == null)
        {
            Move(to);
            return;
        }
        figure.Append("<a:lnTo>");
        Point(at = to);
        figure.Append("</a:lnTo>");
    }

    void Lines(params ReadOnlySpan<(double, double)> corners)
    {
        Move(corners[0]);
        foreach (var corner in corners[1..])
            Line(corner);
        Close();
    }

    void Curve((double, double) first, (double, double) second, (double, double) to)
    {
        if (figure == null)
            Move(at);
        figure!.Append("<a:cubicBezTo>");
        Point(first);
        Point(second);
        Point(at = to);
        figure.Append("</a:cubicBezTo>");
    }

    /// <summary>A part of an ellipse, by angles in degrees, clockwise ones positive, each quarter of it a curve.</summary>
    void Arc((double X, double Y) center, double across, double down, double from, double sweep, bool apart = false)
    {
        sweep = Math.Clamp(sweep, -360, 360);
        var parts = Math.Max((int)Math.Ceiling(Math.Abs(sweep) / 90 - 1e-9), 1);
        var step = sweep / parts * Math.PI / 180;
        var handle = 4.0 / 3 * Math.Tan(step / 4);
        var angle = from * Math.PI / 180;
        (double X, double Y) On(double a, double along) => (center.X + across * (Math.Cos(a) - along * Math.Sin(a)), center.Y + down * (Math.Sin(a) + along * Math.Cos(a)));
        if (apart || figure == null)
            Move(On(angle, 0));
        else
            Line(On(angle, 0));
        for (var i = 0; i < parts; i++, angle += step)
            Curve(On(angle, handle), On(angle + step, -handle), On(angle + step, 0));
    }

    void Close() => figure?.Append("<a:close/>");

    /// <summary>Ends a figure: what follows is drawn on its own.</summary>
    void End()
    {
        if (figure != null)
        {
            paths.Append("<a:path w=\"").Append(Whole(width)).Append("\" h=\"").Append(Whole(height)).Append('"');
            if (!filled)
                paths.Append(" fill=\"none\"");
            if (!stroked)
                paths.Append(" stroke=\"0\"");
            paths.Append('>').Append(figure).Append("</a:path>");
        }
        (figure, filled, stroked) = (null, true, true);
    }

    string Markup()
    {
        End();
        return "<a:custGeom><a:avLst/>" + (guides.Length > 0 ? "<a:gdLst>" + guides + "</a:gdLst>" : "<a:gdLst/>") + "<a:ahLst/>"
               + (sites.Length > 0 ? "<a:cxnLst>" + sites + "</a:cxnLst>" : "<a:cxnLst/>") + "<a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/>"
               + (paths.Length > 0 ? "<a:pathLst>" + paths + "</a:pathLst>" : "<a:pathLst/>") + "</a:custGeom>";
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Forms that DrawingML draws otherwise

    /// <summary>
    /// The outline of a form that has no twin in DrawingML, or null for the others. The corners follow from the shape's
    /// numbers in 21,600ths of its sides by the rules measured with two sets of numbers each.
    /// </summary>
    public static string? Of(int form, ArtProperties properties)
    {
        const double S = 21600, M = 10800;
        var path = new ArtPath(S, S);
        double N(int number, double usual) => properties[0x146 + number] ?? usual;
        switch (form)
        {
            case 8:
                // A trapezoid stands on its shorter side.
                var slant = N(1, 5400);
                path.Lines((0, 0), (slant, S), (S - slant, S), (S, 0));
                break;
            case 19:
                // An arc is the upper right quarter of an ellipse around the lower left corner: its line, then its field without one.
                path.filled = false;
                path.Arc((0, S), S, S, -90, 90, true);
                path.End();
                path.stroked = false;
                path.Arc((0, S), S, S, -90, 90, true);
                path.Line((0, S));
                path.Close();
                break;
            case 23:
                path.Circle(M);
                path.Circle(M - N(1, 5400), inner: true);
                break;
            case 57:
            {
                // A ring as wide as the number says, with a bar as wide through it from the upper left to the lower right.
                var wide = N(1, 2700);
                var radius = Math.Max(M - wide, 0);
                path.Circle(M);
                if (radius <= wide / 2)
                    break;
                var half = Math.Asin(wide / 2 / radius) * 180 / Math.PI;
                path.Arc((M, M), radius, radius, 45 - half, -180 + 2 * half, true);
                path.Close();
                path.Arc((M, M), radius, radius, 225 - half, -180 + 2 * half, true);
                path.Close();
                break;
            }
            case 76:
            {
                double head = N(1, 6480), shaft = N(2, 8640), tip = N(3, 4320);
                path.Turned((M, 0), (head, tip), (shaft, tip), (shaft, shaft), (tip, shaft), (tip, head));
                break;
            }
            case 83:
            {
                double box = N(1, 5400), head = N(2, 8100), tip = N(3, 2700), shaft = N(4, 9450);
                path.Turned((box, box), (box, shaft), (tip, shaft), (tip, head), (0, M), (tip, S - head), (tip, S - shaft), (box, S - shaft));
                break;
            }
            case 89:
            {
                double head = N(1, 9257), shaft = N(2, 18514), tip = N(3, 6171);
                var (middle, inner) = ((head + S) / 2, head + S - shaft);
                path.Lines((middle, 0), (head, tip), (inner, tip), (inner, inner), (tip, inner), (tip, head), (0, middle), (tip, S), (tip, shaft), (shaft, shaft), (shaft, tip), (S, tip));
                break;
            }
            case 90:
            {
                double head = N(1, 9257), shaft = N(2, 18514), tip = N(3, 7200);
                var inner = head + S - shaft;
                var top = shaft == 0 ? S : S - (shaft - inner) * S / shaft;
                path.Lines(((head + S) / 2, 0), (head, tip), (inner, tip), (inner, top), (0, top), (0, S), (shaft, S), (shaft, tip), (S, tip));
                break;
            }
            case 91:
            {
                // The head points right in the upper half of 12,158; the shaft bends down around a corner 12,427 wide.
                const double Half = 6079, Bend = 12427;
                double neck = Math.Max(N(1, 15126), Bend), above = Math.Clamp(N(2, 2912), 0, Half);
                var foot = (Half - above) * Bend / Half;
                path.Move((S, Half));
                path.Line((neck, 0));
                path.Line((neck, above));
                path.Arc((Bend, 2 * Half), Bend, 2 * Half - above, -90, -90);
                path.Line((0, S));
                path.Line((foot, S));
                path.Arc((Bend, 2 * Half), Bend - foot, above, -180, 90);
                path.Line((neck, 2 * Half - above));
                path.Line((neck, 2 * Half));
                path.Close();
                break;
            }
            case 93:
            {
                double neck = Math.Max(N(1, 16200), 3375), above = N(2, 5400);
                path.Lines((neck, 0), (neck, above), (3375, above), (3375, S - above), (neck, S - above), (neck, S), (S, M));
                path.End();
                path.Lines((1350, above), (1350, S - above), (2700, S - above), (2700, above));
                path.End();
                path.Lines((0, above), (0, S - above), (675, S - above), (675, above));
                break;
            }
            case 95:
            {
                // A ring open to both sides of the vertical by the same angle, clockwise from the number's to its mirror image.
                var from = N(1, 180 << 16) / 65536;
                var inner = Math.Clamp(N(2, 5400), 0, M);
                var sweep = Turn(180 - 2 * from);
                path.Arc((M, M), inner, inner, from, sweep, true);
                path.Arc((M, M), M, M, from + sweep, -sweep);
                path.Close();
                break;
            }
            case 99 or 100:
            {
                // The band runs from the first angle to the second; its head reaches a quarter of the radius beyond it.
                double from = N(1, -180 << 16) / 65536, to = N(2, 0) / 65536, inner = Math.Clamp(N(3, 5400), 0, M);
                var sweep = Turn(to - from);
                var (sine, cosine) = Math.SinCos(to * Math.PI / 180);
                double middle = (inner + M) / 2, half = 13500 - middle;
                path.Arc((M, M), inner, inner, to, -sweep, true);
                path.Arc((M, M), M, M, from, sweep);
                path.Line((M + 13500 * cosine, M + 13500 * sine));
                path.Line((M + middle * cosine - half * sine, M + middle * sine + half * cosine));
                path.Line((M + (middle - half) * cosine, M + (middle - half) * sine));
                path.Close();
                break;
            }
            case 101:
            {
                // An arrow up from the left, around and down to its tip; it has no numbers (measured).
                const double Neck = 8310, Foot = 6110, Inner = 5842;
                path.Move((15662, 14285));
                path.Line((S, Neck));
                path.Line((18630, Neck));
                path.Arc((9250, Neck), 18630 - 9250, Neck, 0, -90);
                path.Arc((9250, 8485), 9250, 8485, -90, -90);
                path.Line((0, S));
                path.Line((Foot, S));
                path.Arc((Foot + 2797, Neck), 2797, Neck - Inner, -180, 90);
                path.Arc((9725, Neck), 2795, Neck - Inner, -90, 90);
                path.Line((9725, Neck));
                path.Close();
                break;
            }
            case 182:
            {
                double head = N(1, 6480), shaft = N(2, 8640), tip = N(3, 6171);
                var scale = 1 - head / S;
                if (scale <= 0)
                    return null;
                double side = tip * scale, top = head / scale, bar = shaft / scale, under = S - (bar - top);
                path.Lines((M, 0), (head, tip), (shaft, tip), (shaft, bar), (side, bar), (side, top), (0, (S + top) / 2), (side, S), (side, under),
                    (S - side, under), (S - side, S), (S, (S + top) / 2), (S - side, top), (S - side, bar), (S - shaft, bar), (S - shaft, tip), (S - head, tip));
                break;
            }
            default:
                return null;
        }
        return path.Markup();

        static double Turn(double angle)
        {
            angle %= 360;
            return angle <= 0 ? angle + 360 : angle;
        }
    }

    void Circle(double radius, bool inner = false)
    {
        Arc((10800, 10800), Math.Max(radius, 0), Math.Max(radius, 0), 180, inner ? -360 : 360, true);
        Close();
    }

    /// <summary>A figure whose corners repeat with each quarter of a turn, given up to the first of them, counterclockwise.</summary>
    void Turned(params ReadOnlySpan<(double X, double Y)> corners)
    {
        for (var turn = 0; turn < 4; turn++)
        {
            foreach (var (x, y) in corners)
            {
                (double, double) corner = turn switch { 0 => (x, y), 1 => (y, 21600 - x), 2 => (21600 - x, 21600 - y), _ => (21600 - y, x) };
                if (turn == 0 && figure == null)
                    Move(corner);
                else
                    Line(corner);
            }
        }
        Close();
    }
}
