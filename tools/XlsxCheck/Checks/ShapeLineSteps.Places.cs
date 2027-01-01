using System.Globalization;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Pptx;
using FreeSlate.Skia;
using SkiaSharp;

namespace XlsxCheck.Checks;

public sealed partial class ShapeLineSteps
{
    /// <summary>
    /// Where bent lines, connectors, pictures, blocks of text and East Asian vertical text stand on a slide's pixels. What is expected is measured in PowerPoint's own pictures
    /// of the same slides, in the same way as in ours; a picture's box and the edges of text lie at fractions of a pixel.
    /// </summary>
    void PlacesOnPixels()
    {
        // Turn, mirrored, place and size in EMU, the bend (or the line's width): per segment whether it is level or upright, where it is looked at, and the middle of its line.
        foreach (var slide in new[] { BentLines1, BentLines2 })
            Segments("a bent line", slide, 9, (v, line) => Bent("p:sp", "nvSpPr", "cNvSpPr", "bentConnector3", v, $"<a:gd name=\"adj1\" fmla=\"val {v[6]}\"/>", "9525", ""));
        foreach (var slide in new[] { Connectors1, Connectors2 })
            Segments("a connector", slide, 11, (v, line) => Bent("p:cxnSp", "nvCxnSpPr", "cNvCxnSpPr", "bentConnector2", v, "", v[6], "<a:tailEnd type=\"triangle\"/>"));

        // A light picture with a dark block in the middle half of it, place and size in EMU: the block's left, right, top and bottom.
        using var drawn = new SKBitmap(120, 80);
        for (var (x, y) = (0, 0); y < 80; (x, y) = x == 119 ? (0, y + 1) : (x + 1, y))
            drawn.SetPixel(x, y, x is >= 30 and < 90 && y is >= 20 and < 60 ? SKColors.Black : SKColors.White);
        using var png = drawn.Encode(SKEncodedImageFormat.Png, 100);
        foreach (var (rows, crop) in new[] { (Pictures, ""), (CroppedPictures, "<a:srcRect l=\"10000\" t=\"10000\" r=\"10000\" b=\"10000\"/>") })
        {
            var places = Rows(rows);
            using var seen = Seen(string.Concat(places.Select(r => r.Head.Split(' ')).Select(v => "<p:pic><p:nvPicPr><p:cNvPr id=\"2\" name=\"p\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rId9\"/>"
                + $"{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{Box(v[0], v[1], v[2], v[3])}</p:spPr></p:pic>")), png.ToArray());
            foreach (var (head, expected) in places)
            {
                var v = head.Split(' ').Select(t => int.Parse(t, CultureInfo.InvariantCulture) / 9525.0).ToArray();
                var (x, y) = ((int)v[0] - 3, (int)v[1] - 3);
                var (l, r) = Edges([.. Enumerable.Range(0, (int)(v[0] + v[2]) + 4 - x).Select(i => Enumerable.Range(30, 20).Average(j => Dark(seen, x + i, y + j)))]);
                var (t, b) = Edges([.. Enumerable.Range(0, (int)(v[1] + v[3]) + 4 - y).Select(j => Enumerable.Range(50, 20).Average(i => Dark(seen, x + i, y + j)))]);
                Is($"{(crop.Length > 0 ? "a cropped picture" : "a picture")} at {v[0]:0.###}, {v[1]:0.###}, {v[2]:0.###} by {v[3]:0.###}", expected, Near(expected, 0.15, x + l, x + r, y + t, y + b));
            }
        }

        // Font, size, anchor, top and least height of a row of 25 boxes, which stand 0, 0.2 … 0.8 pixels lower and are as much higher: the foot of an I from the top.
        foreach (var slide in new[] { SmallText, LargeText })
        {
            var rows = Rows(slide).Select(r => (Head: Heading().Match(r.Head), r.Expected)).Select(r => (Font: r.Head.Groups[1].Value, Size: int.Parse(r.Head.Groups[2].Value, CultureInfo.InvariantCulture),
                Anchor: r.Head.Groups[3].Value, Top: int.Parse(r.Head.Groups[4].Value, CultureInfo.InvariantCulture), Height: int.Parse(r.Head.Groups[5].Value, CultureInfo.InvariantCulture), r.Expected)).ToList();
            using var seen = Seen(string.Concat(rows.SelectMany(r => Enumerable.Range(0, 25).Select(i => Text(8 + i * 50, r.Top + i / 5 * 0.2, 20, r.Height + i % 5 * 0.2, $"wrap=\"none\" anchor=\"{r.Anchor}\"", r.Font, r.Size, "I")))));
            foreach (var r in rows)
                Is($"text of {r.Size} points in {r.Font}, anchor {r.Anchor}", r.Expected, Near(r.Expected, slide == SmallText ? 0.1 : 0.3, [.. Enumerable.Range(0, 25).Select(i => Foot(seen, 6 + i * 50, 36, r.Top - 2, r.Height + 7) - 2)]));
        }

        // East Asian vertical text at 15 sizes: how far its baseline lies from the right of its box.
        double[] sizes = [12, 15, 18, 20, 22.5, 24, 28, 30, 33, 36, 40, 44, 48, 54, 60];
        foreach (var slide in new[] { Vertical1, Vertical2 })
        {
            var rows = Rows(slide);
            using var seen = Seen(string.Concat(rows.SelectMany((r, j) => sizes.Select((size, i) => Text(10 + i * 84, 10 + j * 178, 80, 170, "vert=\"eaVert\" wrap=\"none\"", r.Head, size, "HH")))));
            foreach (var (r, j) in rows.Select((r, j) => (r, j)))
                Is($"vertical text in {r.Head}", r.Expected, string.Join(" ", sizes.Select((_, i) => $"{80 - Foot(seen, 8 + i * 84, 86, 8 + j * 178, 172, true):0}")));
        }
    }

    void Segments(string name, string slide, int window, Func<string[], string, string> shape)
    {
        var rows = Rows(slide);
        using var seen = Seen(string.Concat(rows.Select(r => shape(r.Head.Split(' '), ""))));
        foreach (var (head, expected) in rows)
        {
            var parts = expected.Split(", ").Select(p => p.Split(' ')).ToList();
            var found = parts.Select(p =>
            {
                var (level, x, y) = (p[0] == "h", int.Parse(p[1], CultureInfo.InvariantCulture), int.Parse(p[2], CultureInfo.InvariantCulture));
                // The window lies about the exact place, which is at most a pixel beside the line's.
                var from = (int)double.Parse(p[3], CultureInfo.InvariantCulture) - window / 2;
                var dark = Enumerable.Range(from, window).Select(k => (Place: k + 0.5, Weight: level ? Dark(seen, x, k) : Dark(seen, k, y))).ToList();
                return dark.Sum(d => d.Place * d.Weight) / Math.Max(1e-6, dark.Sum(d => d.Weight));
            }).ToArray();
            var places = string.Join(" ", parts.Select(p => p[3]));
            Is($"{name}, {head}", places, Near(places, 0.07, found));
        }
    }

    static string Bent(string element, string named, string kind, string preset, string[] v, string guide, string width, string end) =>
        $"<{element}><p:{named}><p:cNvPr id=\"2\" name=\"s\"/><p:{kind}/><p:nvPr/></p:{named}><p:spPr><a:xfrm rot=\"{int.Parse(v[0], CultureInfo.InvariantCulture) * 60000}\"{(v[1].Contains('h', StringComparison.Ordinal) ? " flipH=\"1\"" : "")}"
        + $"{(v[1].Contains('v', StringComparison.Ordinal) ? " flipV=\"1\"" : "")}><a:off x=\"{v[2]}\" y=\"{v[3]}\"/><a:ext cx=\"{v[4]}\" cy=\"{v[5]}\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst>{guide}</a:avLst></a:prstGeom><a:noFill/>"
        + $"<a:ln w=\"{width}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill>{end}</a:ln></p:spPr></{element}>";

    static string Box(string x, string y, string w, string h) => $"<a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";

    static string Text(double x, double y, double w, double h, string body, string font, double size, string text)
    {
        static string Emu(double v) => Math.Round(v * 9525).ToString(CultureInfo.InvariantCulture);
        return $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"t\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{Box(Emu(x), Emu(y), Emu(w), Emu(h))}<a:noFill/></p:spPr><p:txBody><a:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" {body}/><a:lstStyle/>"
            + $"<a:p><a:pPr algn=\"l\"><a:spcBef><a:spcPts val=\"0\"/></a:spcBef><a:buNone/></a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"{size * 100:0}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:latin typeface=\"{font}\"/></a:rPr><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>";
    }

    static List<(string Head, string Expected)> Rows(string table) =>
        [.. table.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(l => l.Split(": ")).Select(p => (p[0], p[1]))];

    /// <summary>The picture of a slide that holds these objects on white.</summary>
    static SKBitmap Seen(string objects, byte[]? picture = null) =>
        Of("<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"w\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>" + Box("0", "0", "12192000", "6858000") + "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>" + objects,
            file => SKBitmap.Decode(SkiaScene.Png(PptxConverter.ToScenes(file)[0])), picture);

    static double Dark(SKBitmap seen, int x, int y) => x < 0 || y < 0 || x >= seen.Width || y >= seen.Height ? 0 : seen.GetPixel(x, y) is var c ? (255 - (c.Red + c.Green + c.Blue) / 3.0) / 255 : 0;

    /// <summary>Where a dark block about the middle of a row of pixels begins and ends.</summary>
    static (double From, double To) Edges(double[] row)
    {
        var full = row.Order().TakeLast(20).ElementAt(10);
        var middle = row.Length / 2;
        return (middle - row.Take(middle).Sum() / full, middle + row.Skip(middle).Sum() / full);
    }

    /// <summary>How far the letters in a window reach down from its top, or (<paramref name="left"/>) where they begin from its left.</summary>
    static double Foot(SKBitmap seen, int x, int width, int y, int height, bool left = false)
    {
        var rows = left ? Enumerable.Range(0, width).Select(i => Enumerable.Range(0, height).Sum(j => Dark(seen, x + i, y + j))).ToArray()
            : Enumerable.Range(0, height).Select(j => Enumerable.Range(0, width).Sum(i => Dark(seen, x + i, y + j))).ToArray();
        if (left)
        {
            var first = Array.FindIndex(rows, r => r > 0.5);
            return first + 1 - Math.Min(1, rows[first] / rows[first + 1]) - 2;
        }
        var last = Array.FindLastIndex(rows, r => r > 0.05 * rows.Max());
        return last + Math.Min(1, rows[last] / Math.Max(1e-6, rows[last - 1]));
    }

    /// <summary>What is expected where every number found is as near to it as this; else what is found.</summary>
    static string Near(string expected, double tolerance, params double[] found)
    {
        var numbers = expected.Split(' ').Select(t => double.Parse(t, CultureInfo.InvariantCulture)).ToList();
        return numbers.Count == found.Length && numbers.Zip(found).All(p => Math.Abs(p.First - p.Second) <= tolerance) ? expected : string.Join(" ", found.Select(f => f.ToString("0.##", CultureInfo.InvariantCulture)));
    }

    [GeneratedRegex("^(.+) (\\d+) (b|ctr|t) (\\d+) (\\d+)$")]
    private static partial Regex Heading();

    const string BentLines1 = """
        0 - 728662 406598 1238250 960834 30000: h 95 42 43.5, v 115 93 115.5, h 160 143 144.5
        0 h 3581995 403026 1240035 959048 50000: h 473 42 42.5, v 441 92 441.5, h 408 142 143.5
        0 v 6443067 407193 1240035 956667 30000: h 695 143 143.5, v 715 92 715.88, h 761 42 43.5
        0 hv 9299971 407789 1243012 955476 50000: h 1074 143 143.5, v 1041 92 1042, h 1008 42 43.5
        90 - 726876 2039540 1240631 960834 30000: v 191 218 192.5, h 141 238 239, v 90 284 91.5
        90 h 3583781 2038350 1238250 956071 30000: v 491 309 491.5, h 441 290 290.5, v 391 244 391.5
        90 v 6441876 2041326 1243607 958453 30000: v 691 218 691.5, h 741 238 239, v 791 284 792.5
        90 hv 9299971 2041326 1241821 959643 50000: v 991 297 991.5, h 1041 264 265, v 1091 232 1092.5
        180 - 723900 3683198 1245989 955476 30000: h 187 486 487.5, v 167 436 168.25, h 121 386 387.5
        180 h 3586162 3677840 1244203 957857 61803: h 416 486 487.5, v 457 436 457.5, h 482 386 386.5
        180 v 6438900 3682603 1239440 957857 50000: h 773 386 387.5, v 741 436 741.5, h 708 487 487.5
        180 hv 9301757 3685579 1244203 955476 50000: h 1009 386 387.5, v 1041 437 1042.5, h 1074 487 487.5
        270 - 732829 5317926 1238845 957262 30000: v 91 654 92.5, h 141 634 635.5, v 192 589 192.5
        270 h 3587948 5322093 1238250 960239 50000: v 391 576 391.5, h 441 609 609.5, v 492 641 492.5
        270 v 6446043 5314950 1246584 953095 61803: v 792 633 792.5, h 742 592 593.25, v 692 567 692.5
        270 hv 9299376 5318521 1240035 956667 50000: v 1091 576 1092.5, h 1041 608 609, v 991 641 991.5
        """;

    const string BentLines2 = """
        0 - 724495 405407 1244798 957262 50000: h 108 42 43.5, v 141 92 142, h 174 143 143.5
        0 h 3586162 405407 1244203 955476 61803: h 466 42 43.5, v 426 92 426.63, h 401 142 143.5
        0 v 6438900 408979 1243012 958453 61803: h 716 143 144.5, v 756 93 756.88, h 781 42 43.5
        0 hv 9301162 408384 1243607 959048 50000: h 1074 143 144.5, v 1041 93 1042, h 1009 42 43.5
        90 - 728662 2044898 1245989 959048 30000: v 192 219 192.5, h 141 238 239.5, v 91 284 92.5
        90 h 3589734 2044898 1244203 954881 61803: v 492 289 492.5, h 442 249 249.75, v 392 224 392.5
        90 v 6441876 2041921 1244798 961429 50000: v 691 232 691.5, h 741 264 265, v 792 297 792.5
        90 hv 9297590 2046089 1241226 960239 50000: v 990 297 991.5, h 1041 265 265.5, v 1091 232 1092.5
        180 - 728662 3676650 1241821 955476 61803: h 166 486 486.5, v 126 436 126.63, h 101 386 386.5
        180 h 3589734 3679626 1242417 955476 61803: h 417 486 487.5, v 457 436 457.88, h 482 386 386.5
        180 v 6439495 3685579 1242417 955476 30000: h 786 386 387.5, v 767 437 767.5, h 721 487 487.5
        180 hv 9298781 3678435 1244203 955476 50000: h 1008 386 386.5, v 1041 436 1042, h 1074 486 486.5
        270 - 727471 5315545 1245989 960834 50000: v 91 641 91.5, h 141 608 609, v 192 575 192.5
        270 h 3588543 5316140 1241821 956667 61803: v 391 583 392.5, h 441 623 624.5, v 492 648 492.5
        270 v 6445448 5314950 1244798 959643 50000: v 792 641 792.5, h 742 608 609, v 691 575 692.5
        270 hv 9304139 5316735 1244798 953095 61803: v 1092 583 1092.5, h 1042 623 624.5, v 992 648 992.5
        """;

    const string Connectors1 = """
        90 v 386357 327421 1245989 1053107 12700: v 50 76 51.5, h 94 155 155.5
        180 v 6388893 327421 1242417 1051321 12700: h 749 34 34.5, v 670 78 671.5
        180 hv 381595 2001440 1247179 1050131 12700: h 92 210 210.5, v 170 254 171.5
        0 v 6384131 2006203 1240035 1051321 12700: h 722 320 322, v 800 276 800.75
        180 - 385167 3677245 1245989 1053703 12700: h 118 496 497.25, v 40 452 40.5
        270 hv 6390084 3679031 1239440 1047750 12700: v 790 428 791.5, h 746 506 506.75
        """;

    const string Connectors2 = """
        90 - 382190 326826 1242417 1052512 19050: v 160 76 160.5, h 116 154 154.5
        0 v 6384131 331589 1247179 1050131 19050: h 722 145 145.25, v 801 100 801
        90 h 389334 2006203 1243012 1048940 19050: v 161 278 161.13, h 117 200 200
        270 v 6385321 2009179 1244203 1047750 19050: v 790 278 791, h 746 200 201
        0 - 386357 3679626 1239440 1049535 19050: h 92 386 386, v 170 430 171.13
        180 h 6382940 3678435 1245393 1050726 19050: h 722 496 496.5, v 800 452 800.75
        """;

    const string Pictures = """
        114300 114300 1143000 762000: 42 102 32 72
        1601390 117871 1148953 770334: 198.26 258.74 32.26 72.74
        3088481 121443 1145381 769143: 354 414 33 73
        4575571 115490 1151334 767953: 510.26 570.74 32.26 72.74
        6062662 119062 1147762 766762: 666.26 726.74 32.26 72.74
        7549753 122634 1144190 765571: 823 883 33 73
        9036843 116681 1150143 764381: 979 1039 32 72
        10523934 120253 1146571 763190: 1135 1195 33 73
        114300 1734740 1146571 763190: 42 102 202 242
        1601390 1738312 1143000 762000: 198 258 202 242
        3088481 1741884 1148953 770334: 354.26 414.74 203.26 243.74
        4575571 1735931 1145381 769143: 510.26 570.74 202.26 242.74
        6062662 1739503 1151334 767953: 666.26 726.74 203 243
        7549753 1733550 1147762 766762: 823 883 202 242
        9036843 1737121 1144190 765571: 979 1039 202.26 242.74
        10523934 1740693 1150143 764381: 1135.26 1195.74 203 243
        114300 3355181 1150143 764381: 42.26 102.74 372 412
        1601390 3358753 1146571 763190: 198 258 373 413
        3088481 3352800 1143000 762000: 354 414 372 412
        4575571 3356371 1148953 770334: 510.26 570.74 372.26 412.74
        6062662 3359943 1145381 769143: 666.26 726.74 373 413
        7549753 3353990 1151334 767953: 823 883 372.26 412.74
        9036843 3357562 1147762 766762: 979 1039 372.26 412.74
        10523934 3361134 1144190 765571: 1135 1195 373 413
        114300 4975621 1144190 765571: 42 102 542.26 582.74
        1601390 4979193 1150143 764381: 198.26 258.74 543 583
        3088481 4973240 1146571 763190: 354.26 414.74 542 582
        4575571 4976812 1143000 762000: 510 570 542 582
        6062662 4980384 1148953 770334: 666.26 726.74 543.26 583.74
        7549753 4974431 1145381 769143: 823 883 542.26 582.74
        9036843 4978003 1151334 767953: 979.26 1039.74 543 583
        10523934 4972050 1147762 766762: 1135 1195 542 582
        """;

    const string CroppedPictures = """
        114300 114300 1143000 762000: 34.5 109.5 27 77
        1601390 117871 1148953 770334: 190.65 266.35 27.22 77.78
        3088481 121443 1145381 769143: 346.5 421.5 28 78
        4575571 115490 1151334 767953: 502.65 578.35 27.22 77.78
        6062662 119062 1147762 766762: 658.65 734.35 27.22 77.78
        7549753 122634 1144190 765571: 815.5 890.5 28 78
        9036843 116681 1150143 764381: 971.5 1046.5 27 77
        10523934 120253 1146571 763190: 1127.5 1202.5 28 78
        114300 1734740 1146571 763190: 34.5 109.5 197 247
        1601390 1738312 1143000 762000: 190.5 265.5 197 247
        3088481 1741884 1148953 770334: 346.65 422.35 198.22 248.78
        4575571 1735931 1145381 769143: 502.65 578.35 197.22 247.78
        6062662 1739503 1151334 767953: 658.65 734.35 198 248
        7549753 1733550 1147762 766762: 815.5 890.5 197 247
        9036843 1737121 1144190 765571: 971.5 1046.5 197.22 247.78
        10523934 1740693 1150143 764381: 1127.65 1203.35 198 248
        114300 3355181 1150143 764381: 34.65 110.35 367 417
        1601390 3358753 1146571 763190: 190.5 265.5 368 418
        3088481 3352800 1143000 762000: 346.5 421.5 367 417
        4575571 3356371 1148953 770334: 502.65 578.35 367.22 417.78
        6062662 3359943 1145381 769143: 658.65 734.35 368 418
        7549753 3353990 1151334 767953: 815.5 890.5 367.22 417.78
        9036843 3357562 1147762 766762: 971.5 1046.5 367.22 417.78
        10523934 3361134 1144190 765571: 1127.5 1202.5 368 418
        114300 4975621 1144190 765571: 34.5 109.5 537.22 587.78
        1601390 4979193 1150143 764381: 190.65 266.35 538 588
        3088481 4973240 1146571 763190: 346.65 422.35 537 587
        4575571 4976812 1143000 762000: 502.5 577.5 537 587
        6062662 4980384 1148953 770334: 658.65 734.35 538.22 588.78
        7549753 4974431 1145381 769143: 815.5 890.5 537.22 587.78
        9036843 4978003 1151334 767953: 971.65 1047.35 538 588
        10523934 4972050 1147762 766762: 1127.5 1202.5 537 587
        """;

    const string SmallText = """
        Arial 12 b 4 23: 20 20 20 20 21 20 20 20 21 21 20 20 21 21 21 20 21 21 21 21 21 21 21 21 21
        Arial 12 ctr 34 23: 18 18 18 18 18 18 18 18 18 19 18 18 19 19 19 19 19 19 19 19 19 19 19 19 19
        Arial 12 t 64 23: 16 16 16 16 16 16 16 16 16 16 16 16 16 16 16 17 17 17 17 17 17 17 17 17 17
        Calibri 16 b 94 29: 23 24 24 24 24 24 24 24 24 24 24 24 24 24 25 24 24 24 25 25 24 24 25 25 25
        Calibri 16 ctr 130 29: 22 22 22 22 22 22 22 22 22 22 22 22 22 22 23 22 22 23 23 23 23 23 23 23 23
        Calibri 16 t 166 29: 20 20 20 20 20 20 20 20 20 20 20 20 20 20 20 21 21 21 21 21 21 21 21 21 21
        Times New Roman 18 b 202 32: 26 26 27 27 27 26 27 27 27 27 27 27 27 27 27 27 27 27 27 28 27 27 27 28 28
        Times New Roman 18 ctr 241 32: 25 25 25 25 25 25 25 25 25 25 25 25 25 25 25 25 25 25 26 26 25 26 26 26 26
        Times New Roman 18 t 280 32: 23 23 23 23 23 23 23 23 23 23 23 23 23 23 23 24 24 24 24 24 24 24 24 24 24
        Arial 20 b 319 36: 30 30 30 31 31 30 30 31 31 31 30 31 31 31 31 31 31 31 31 31 31 31 31 31 32
        Arial 20 ctr 362 36: 28 28 28 28 28 28 28 28 29 29 28 29 29 29 29 29 29 29 29 29 29 29 29 29 29
        Arial 20 t 405 36: 26 26 26 26 26 26 26 26 26 26 26 26 26 26 26 27 27 27 27 27 27 27 27 27 27
        """;

    const string LargeText = """
        Arial 24 b 4 42: 34.75 35 35 35.25 35.5 35 35 35.25 35.5 35.75 35 35.25 35.5 35.75 36 35.25 35.5 35.75 36 36 35.5 35.75 36 36 36.25
        Arial 24 ctr 53 42: 33 33 33 33.25 33.25 33 33.25 33.25 33.5 33.5 33.25 33.5 33.5 33.5 33.75 33.5 33.5 33.75 33.75 34 33.75 33.75 34 34 34
        Arial 24 t 102 42: 31 31 31 31 31 31.25 31.25 31.25 31.25 31.25 31.5 31.5 31.5 31.5 31.5 31.75 31.75 31.75 31.75 31.75 32 32 32 32 32
        Calibri 28 b 151 48: 38.4 38.58 38.71 38.96 39.2 38.58 38.71 38.96 39.2 39.4 38.71 38.96 39.2 39.4 39.58 38.96 39.2 39.4 39.58 39.71 39.2 39.4 39.58 39.71 39.96
        Calibri 28 ctr 206 48: 36.71 36.9 36.96 37.13 37.2 36.96 37.13 37.2 37.22 37.4 37.2 37.22 37.4 37.46 37.58 37.4 37.46 37.58 37.69 37.71 37.58 37.69 37.71 37.9 37.96
        Calibri 28 t 261 48: 35.2 35.2 35.2 35.2 35.2 35.4 35.4 35.4 35.4 35.4 35.58 35.58 35.58 35.58 35.58 35.71 35.71 35.71 35.71 35.71 35.96 35.96 35.96 35.96 35.96
        Times New Roman 32 b 316 55: 45 45 45.31 45.72 46 45 45.31 45.72 46 46 45.31 45.72 46 46 46 45.72 46 46 46 46.31 46 46 46 46.31 46.72
        Times New Roman 32 ctr 378 55: 43 43 43.3 43.31 43.69 43.3 43.31 43.69 43.72 43.77 43.69 43.72 43.77 44 44 43.77 44 44 44 44 44 44 44 44 44.3
        Times New Roman 32 t 440 55: 41 41 41 41 41 41.31 41.31 41.31 41.31 41.31 41.72 41.72 41.72 41.72 41.72 42 42 42 42 42 42 42 42 42 42
        Calibri Light 44 b 502 74: 58.83 58.95 59.2 59.41 59.61 58.95 59.2 59.41 59.61 59.83 59.2 59.41 59.61 59.83 59.95 59.41 59.61 59.83 59.95 60.2 59.61 59.83 59.95 60.2 60.41
        Calibri Light 44 ctr 583 74: 56.95 57.15 57.2 57.34 57.41 57.2 57.34 57.41 57.45 57.61 57.41 57.45 57.61 57.67 57.83 57.61 57.67 57.83 57.89 57.95 57.83 57.89 57.95 58.15 58.2
        Calibri Light 44 t 664 74: 55.2 55.2 55.2 55.2 55.2 55.41 55.41 55.41 55.41 55.41 55.61 55.61 55.61 55.61 55.61 55.83 55.83 55.83 55.83 55.83 55.95 55.95 55.95 55.95 55.95
        """;

    const string Vertical1 = """
        Calibri: 15 19 22 25 28 30 35 38 41 45 50 55 60 68 75
        Arial: 16 19 22 25 28 30 35 38 41 46 50 55 60 68 76
        Times New Roman: 15 19 22 25 28 30 35 37 41 45 50 55 60 67 75
        Segoe UI: 17 20 24 27 30 32 37 41 44 49 54 59 65 73 81
        """;

    const string Vertical2 = """
        Cambria: 16 19 23 26 29 31 36 39 42 46 51 56 61 69 77
        Verdana: 16 20 24 27 30 32 37 40 43 48 53 58 63 72 80
        Georgia: 16 19 22 25 28 30 35 38 41 46 51 55 60 68 76
        Consolas: 15 19 22 25 28 30 34 37 41 45 50 55 59 67 75
        """;
}
