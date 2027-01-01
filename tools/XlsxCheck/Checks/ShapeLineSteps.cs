using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>
/// The lines of shapes and around pictures: which corners are pointed, where the border of a picture runs, how the bars of callouts end, and
/// pictures in shapes whose parts are lit differently. All of it as PowerPoint and Word draw it.
/// </summary>
public sealed partial class ShapeLineSteps : SmallSteps
{
    public override string Name => "shapelines";

    public override void Run(string folder)
    {
        // A line 12 px wide that says nothing about its corners: pointed on some shapes only.
        foreach (var (shape, join) in new[] { ("rect", "round"), ("rightArrow", "miter"), ("leftArrow", "round"), ("upArrow", "miter"), ("star5", "miter"), ("star6", "round"), ("plus", "miter"), ("homePlate", "round"), ("chevron", "miter") })
            Is($"the corners of a {shape}", join, Joined().Match(Lines(Shape(shape, Line("")))[0].Attributes) is { Success: true } said ? said.Groups[1].Value : "miter");
        Is("the corners of an arrow beveled", "bevel", Joined().Match(Lines(Shape("rightArrow", Line("<a:bevel/>")))[0].Attributes).Groups[1].Value);

        // The border of a picture 96 by 72 px at (96, 96): half its width outside, in the holes inside.
        string Border(string shape, string more = "", string attributes = "") => string.Join(" | ", Lines(Picture(shape, Line(more, attributes))).SelectMany(l => Boxes(l.Data)));
        Is("around a rectangle", "-6 -6 102 78", Border("rect"));
        Is("around an ellipse", "-6 -6 102 78", Border("ellipse"));
        Is("around a diamond", "-10 -7.5 106 79.5", Border("diamond"));
        Is("around and in a frame", "-6 -6 102 78 | 15 15 81 57", Border("frame"));
        Is("a double line around a rectangle", "-2 -2 98 74 | -10 -10 106 82", Border("rect", attributes: " cmpd=\"dbl\""));
        Is("a double line around a diamond", "-3.33 -2.5 99.33 74.5 | -16.67 -12.5 112.67 84.5", Border("diamond", attributes: " cmpd=\"dbl\""));
        // In the notch of a heart both sides run on to where they meet.
        var heart = Points(Lines(Picture("heart", Line("")))[0].Data);
        Is("in the notch of a heart", "6.97", heart.Where(p => Math.Abs(p.X - 48) < 8 && p.Y < 30).Max(p => p.Y).ToString("0.##", CultureInfo.InvariantCulture));

        // The bar of a callout is a line there and back: closed, with round ends.
        Is("the bar of a callout", "MLZ", string.Concat(Lines(Shape("accentCallout1", Line("")))[0].Data.Where(char.IsAsciiLetterUpper)));

        // A flat shape 120 pt before its plane and 150 pt behind it is larger and smaller in perspective. The back of a body shows its fill within its
        // line, whatever their colors.
        string Body(string camera, string body, string line = "") =>
            Shape("rect", line).Replace("</p:spPr>", $"<a:scene3d>{camera}<a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d>{body}</p:spPr>", StringComparison.Ordinal);
        Is("a shape before its plane", true, Measures(107.8, 80.9, Body("<a:camera prst=\"perspectiveFront\"/>", "<a:sp3d z=\"1524000\"/>")));
        Is("a shape behind its plane", true, Measures(84.4, 63.3, Body("<a:camera prst=\"perspectiveFront\"/>", "<a:sp3d z=\"-1905000\"/>")));
        var behind = Pixels(Body("<a:camera prst=\"orthographicFront\"><a:rot lat=\"1200000\" lon=\"12600000\" rev=\"0\"/></a:camera>", "<a:sp3d extrusionH=\"381000\"/>", Line("")));
        Is("the back of a body with a line", true, behind.Count(p => p.Color.Blue > p.Color.Red) > 3500 && behind.Count(p => p.Color.Red > p.Color.Blue + 40) > 1500);
        // The backs of boxes under the old perspective cameras, and a front turned by 20 degrees: their right and top edges from the
        // middle, in points, as PowerPoint draws them.
        Is("a box of 300 points, 288 deep", "178 -178", Edges("legacyPerspectiveTopRight", 300, 0, -288));
        Is("one 576 deep", "194 -194", Edges("legacyPerspectiveTopRight", 300, 0, -576));
        Is("one of 100 points", "78 -78", Edges("legacyPerspectiveTopRight", 100, 0, -288));
        Is("one before its plane", "125 -125", Edges("legacyPerspectiveTopRight", 300, 0, 144));
        Is("from above only", "83 -194", Edges("legacyPerspectiveTop", 300, 0, -576));
        Is("from the front", "83 -83", Edges("legacyPerspectiveFront", 300, 0, -576));
        Is("turned by 20 degrees", "133 -142", Edges("legacyPerspectiveTopRight", 300, 20, 0));
        // A line of 60 letters on an ellipse of 300 by 200 points: as long as the ellipse, each letter for itself, however flat it is.
        var bent = string.Concat(Enumerable.Range(0, 60).Select(i => $"<a:r><a:rPr lang=\"en-US\" sz=\"2400\"><a:solidFill><a:srgbClr val=\"{i + 1:X2}0000\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>H</a:t></a:r>"));
        var letters = Drawn("<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"s\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"3810000\" cy=\"2540000\"/></a:xfrm>"
            + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"><a:prstTxWarp prst=\"textCircle\"><a:avLst/></a:prstTxWarp></a:bodyPr><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/>" + bent + "</a:p></p:txBody></p:sp>")
            .OfType<ShapePathItem>().Where(p => p.Fill is SolidFill { Color: { G: 0, B: 0, R: > 0 } }).Select(p => Middle(p.Data)).ToList();
        Is("letters on an ellipse", 60, letters.Count);
        var gaps = letters.Zip(letters.Skip(1), (a, b) => 0.75 * Math.Sqrt((a.X - b.X) * (a.X - b.X) + (a.Y - b.Y) * (a.Y - b.Y))).ToList();
        Is("their distances in points, 13.4 to 13.8 in PowerPoint", true, gaps.Min() > 13.2 && gaps.Max() < 14);

        // The bevel and the face of a translucent shape are one picture: nothing shines through between them.
        var (thin, solid) = (Shape("rect", "", "<a:solidFill><a:srgbClr val=\"FFFFFF\"><a:alpha val=\"90000\"/></a:srgbClr></a:solidFill>"), "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT w=\"130000\" h=\"30000\"/></a:sp3d>");
        Is("a translucent bevel", "1 0", Of(thin.Replace("</p:spPr>", solid + "</p:spPr>", StringComparison.Ordinal), file => PptxConverter.ToHtml(file)) is var html
            ? $"{Regex.Count(html, "<g opacity=\"0.9\">")} {Regex.Count(html, "fill-opacity=\"0.9\" stroke=\"none\"")}" : "");

        // What a matrix takes of the perspective keeps its places.
        Is("the perspective of a tilted shape", true, Of(Shape("rect", "").Replace("</p:spPr>", "<a:scene3d><a:camera prst=\"perspectiveRight\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d></p:spPr>", StringComparison.Ordinal), file => PptxConverter.ToHtml(file))
            .Contains("0.00023", StringComparison.Ordinal));

        // The lid of a can is lighter, the sides of a cube lighter and darker, in pictures too.
        Is("the parts of a can", "1 0 | 0.6 0.4", Lit("can"));
        Is("the parts of a cube", "1 0 | 0.8 0 | 0.8 0.2", Lit("cube"));

        MarksBulletsAndCells();
        PlacesOnPixels();
    }

    static (double X, double Y) Middle(string data)
    {
        var numbers = Regex.Matches(data, @"-?\d*\.?\d+").Select(m => double.Parse(m.Value, CultureInfo.InvariantCulture)).ToList();
        var (xs, ys) = (numbers.Where((_, i) => i % 2 == 0).ToList(), numbers.Where((_, i) => i % 2 == 1).ToList());
        return ((xs.Min() + xs.Max()) / 2, (ys.Min() + ys.Max()) / 2);
    }

    static string Edges(string camera, double size, int turn, double depth)
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var px = size * 96 / 72;
        var seen = Camera.Read(new XElement(a + "scene3d", new XElement(a + "camera", new XAttribute("prst", camera), new XElement(a + "rot", new XAttribute("lat", 0), new XAttribute("lon", turn * 60000), new XAttribute("rev", 0)))))! with { Size = (px, px) };
        var (x, y) = seen.Project(px / 2, -px / 2, depth * 96 / 72);
        return $"{x * 0.75:0} {y * 0.75:0}";
    }

    static string Line(string more, string attributes = "") => $"<a:ln w=\"{12 * 9525}\"{attributes}><a:solidFill><a:srgbClr val=\"D02020\"/></a:solidFill>{more}</a:ln>";

    static string Placed(string shape) => $"<a:xfrm><a:off x=\"{96 * 9525}\" y=\"{96 * 9525}\"/><a:ext cx=\"{96 * 9525}\" cy=\"{72 * 9525}\"/></a:xfrm><a:prstGeom prst=\"{shape}\"><a:avLst/></a:prstGeom>";

    const string Filled = "<a:blip r:embed=\"rId9\"/><a:stretch><a:fillRect/></a:stretch>";

    static string Shape(string shape, string line, string fill = "<a:solidFill><a:srgbClr val=\"4060C0\"/></a:solidFill>") =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"s\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{Placed(shape)}{fill}{line}</p:spPr></p:sp>";

    static string Picture(string shape, string line) => $"<p:pic><p:nvPicPr><p:cNvPr id=\"2\" name=\"p\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>{Filled}</p:blipFill><p:spPr>{Placed(shape)}{line}</p:spPr></p:pic>";

    /// <summary>What a slide that holds one object is drawn with.</summary>
    static List<SceneItem> Drawn(string shape) => Of(shape, file => All(PptxConverter.ToScenes(file)[0].Items).ToList());

    static T Of<T>(string shape, Func<string, T> read, byte[]? picture = null)
    {
        var file = Path.Combine(Path.GetTempPath(), $"shapelines-{Guid.NewGuid():N}.pptx");
        try
        {
            File.WriteAllBytes(file, Saved(shape, picture));
            return read(file);
        }
        finally
        {
            File.Delete(file);
        }
    }

    static byte[] Saved(string shape, byte[]? picture = null)
    {
        var deck = PresentationDocument.New();
        using var stream = new MemoryStream();
        deck.Save(stream);
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            Changed(package, "ppt/slides/slide1.xml", text => text.Replace("</p:spTree>", shape.Replace("r:embed", "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed", StringComparison.Ordinal) + "</p:spTree>", StringComparison.Ordinal));
            Changed(package, "ppt/slides/_rels/slide1.xml.rels", text => text.Replace("</Relationships>", "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/dot.png\"/></Relationships>", StringComparison.Ordinal));
            Changed(package, "[Content_Types].xml", text => text.Contains("\"png\"", StringComparison.Ordinal) ? text : text.Replace("<Default ", "<Default Extension=\"png\" ContentType=\"image/png\"/><Default ", StringComparison.Ordinal));
            using var dot = package.CreateEntry("ppt/media/dot.png").Open();
            dot.Write(picture ?? Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYGD4DwABBAEAX+XDSwAAAABJRU5ErkJggg=="));
        }
        return stream.ToArray();
    }

    static void Changed(ZipArchive package, string part, Func<string, string> change)
    {
        var entry = package.GetEntry(part)!;
        string text;
        using (var reader = new StreamReader(entry.Open()))
            text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(package.CreateEntry(part).Open());
        writer.Write(change(text));
    }

    static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(i => i is IHoldsItems holder ? All(holder.Items) : [i]);

    /// <summary>The pixels that are not white where a shape lies on its slide, beside what the slide's design has at its edge.</summary>
    static List<(int X, int Y, SKColor Color)> Pixels(string shape) => Of(shape, file =>
    {
        using var picture = SKBitmap.Decode(SkiaScene.Png(PptxConverter.ToScenes(file)[0]));
        return Enumerable.Range(60, 160).SelectMany(y => Enumerable.Range(60, 180).Select(x => (X: x, Y: y, Color: picture.GetPixel(x, y))))
            .Where(p => p.Color.Red < 200 || p.Color.Green < 200 || p.Color.Blue < 200).ToList();
    });

    /// <summary>Whether a shape is so many pixels wide and high on its slide, the smoothed ones at its edges aside.</summary>
    static bool Measures(double width, double height, string shape) =>
        Pixels(shape) is { Count: > 0 } seen && Math.Abs(seen.Max(p => p.X) - seen.Min(p => p.X) + 1 - width) < 1.5 && Math.Abs(seen.Max(p => p.Y) - seen.Min(p => p.Y) + 1 - height) < 1.5;

    static List<ShapePathItem> Lines(string shape) => [.. Drawn(shape).OfType<ShapePathItem>().Where(p => p.Outline is { Visible: true })];

    static string Lit(string shape) => string.Join(" | ", Drawn(Shape(shape, "", $"<a:blipFill>{Filled}</a:blipFill>")).OfType<ShapePathItem>().Select(p => p.Fill).OfType<PictureFill>()
        .Select(p => p.Filter is not { Length: > 0 } filter ? "1 0" : Scaled().Match(filter) is var said ? $"{said.Groups[1].Value} {said.Groups[2].Value}" : ""));

    /// <summary>The ends of a path's lines and curves.</summary>
    static List<(double X, double Y)> Points(string data) => [.. Commands().Matches(data).Where(m => m.Groups[1].Value != "Z").Select(m => m.Groups[2].Value.Split(' ', StringSplitOptions.RemoveEmptyEntries)
        .Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray()).Where(v => v.Length > 1).Select(v => (v[^2], v[^1]))];

    /// <summary>The boxes its figures take: left, top, right, bottom.</summary>
    static IEnumerable<string> Boxes(string data)
    {
        // A rectangle's border is written with lines across and down.
        if (Across().Match(data) is { Success: true } r)
        {
            var v = Enumerable.Range(1, 4).Select(i => double.Parse(r.Groups[i].Value, CultureInfo.InvariantCulture)).ToArray();
            return [string.Create(CultureInfo.InvariantCulture, $"{v[0]:0.##} {v[2]:0.##} {v[3]:0.##} {v[1]:0.##}")];
        }
        return data.Split('M', StringSplitOptions.RemoveEmptyEntries).Select(figure => Points("M" + figure)).Select(p =>
            string.Create(CultureInfo.InvariantCulture, $"{p.Min(q => q.X):0.##} {p.Min(q => q.Y):0.##} {p.Max(q => q.X):0.##} {p.Max(q => q.Y):0.##}"));
    }

    [GeneratedRegex("stroke-linejoin=\"(\\w+)\"")]
    private static partial Regex Joined();

    [GeneratedRegex("slope=\"([\\d.]+)\" intercept=\"([\\d.]+)\"")]
    private static partial Regex Scaled();

    [GeneratedRegex("([A-Z])([^A-Z]*)")]
    private static partial Regex Commands();

    [GeneratedRegex("^M(-?[\\d.]+) (-?[\\d.]+)V(-?[\\d.]+)H(-?[\\d.]+)V")]
    private static partial Regex Across();
}
