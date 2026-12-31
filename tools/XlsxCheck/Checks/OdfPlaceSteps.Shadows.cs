using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>
/// Shadows, borders and lines of what stands in a text (see <see cref="OdfPlaceSteps"/>): those of the text's own frames and pictures lie within the size
/// they say, those of what is drawn outside of it, and the text round both keeps from them.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>What a frame 3 cm right of its paragraph's beginning and 1 cm below it says of its place, without any room round it.</summary>
    const string Around = "fo:margin=\"0cm\" style:wrap=\"parallel\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\"";

    static string Cast(string across, string down, string more = "") =>
        $"draw:shadow=\"visible\" draw:shadow-offset-x=\"{across}\" draw:shadow-offset-y=\"{down}\" draw:shadow-color=\"#808080\" draw:shadow-opacity=\"100%\" {more}";

    const string InText = "text:anchor-type=\"paragraph\" svg:x=\"3cm\" svg:y=\"1cm\" svg:width=\"5cm\" svg:height=\"3cm\"";

    /// <summary>A paragraph something stands at, whose words go round it, and one below.</summary>
    static string Round(string frame) => P(frame + "aa " + Words("mmmm", 90) + " bb") + P("zz");

    /// <summary>The shadow of a text's own frame takes its room of the frame: the words in it break earlier and stand beside it, the text round the frame keeps to the whole.</summary>
    void ShadowsOfFrames()
    {
        var words = P("ff " + Words("gggg", 14) + " hh");
        foreach (var (what, shadow) in new[] { ("right and down", "0.3cm 0.3cm"), ("left and down", "-0.3cm 0.3cm"), ("right and up", "0.4cm -0.2cm"), ("left and up", "-0.4cm -0.2cm"), ("down", "0cm 0.5cm") })
            Stand("words of a frame whose shadow falls " + what, "ff, hh, bb, zz", Text(Round(TextBox("F", InText, words)),
                Shape("F", $"{Around} fo:padding=\"0.1cm\" fo:border=\"0.06cm solid #000000\" style:shadow=\"#808080 {shadow}\"", "Frame")));
        foreach (var shadow in new[] { "0.4cm 0.4cm", "-0.4cm -0.4cm" })
        {
            var looks = $"fo:margin=\"0cm\" {Bare} style:shadow=\"#808080 {shadow}\"";
            Stand($"a frame as high as its words, its shadow {shadow}", "ff, hh, bb, zz", Text(P($"<draw:frame draw:style-name=\"F\" text:anchor-type=\"paragraph\" svg:y=\"0cm\" svg:width=\"5cm\"><draw:text-box fo:min-height=\"0.5cm\">{words}</draw:text-box></draw:frame>bb") + P("zz"),
                Shape("F", looks + " style:wrap=\"none\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"center\" style:horizontal-rel=\"paragraph\"", "Frame")));
            Stand($"a frame in the line, its shadow {shadow}", "aa, ff, hh, bb, zz", Text(P("aa " + TextBox("F", "text:anchor-type=\"as-char\" svg:width=\"5cm\" svg:height=\"3cm\"", words) + " bb") + P("zz"),
                Shape("F", looks + " style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", "Frame")));
            Stand($"a frame at the right, its shadow {shadow}", "ff, hh, bb, zz", Text(Round(TextBox("F", "text:anchor-type=\"paragraph\" svg:y=\"0cm\" svg:width=\"5cm\" svg:height=\"3cm\"", words)),
                Shape("F", looks + " style:wrap=\"parallel\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"right\" style:horizontal-rel=\"paragraph\"", "Frame")));
        }
    }

    /// <summary>What is drawn in a text throws its shadow beyond its box, and the text keeps from that; of a picture's line it keeps the whole.</summary>
    void ShadowsOfShapes()
    {
        foreach (var (what, looks) in new[] { ("right and down", Cast("0.5cm", "0.5cm")), ("left and up", Cast("-0.5cm", "-0.3cm")), ("soft all round", Cast("0cm", "0cm", "loext:shadow-blur=\"0.4cm\"")), ("not seen", Cast("0.5cm", "0.5cm").Replace("100%", "0%")),
            ("somewhere", "draw:shadow=\"visible\""), ("somewhere and softly", "draw:shadow=\"visible\" loext:shadow-blur=\"0.4cm\"") })
        {
            Stand("text round a shape whose shadow falls " + what, "bb, zz", Text(Round(Custom("S", InText, "")), Shape("S", $"{Around} draw:stroke=\"none\" {looks}")));
            Stand("text round a drawn picture whose shadow falls " + what, "bb, zz", Text(Round($"<draw:frame draw:style-name=\"S\" {InText}>{Dot}</draw:frame>"), Shape("S", $"{Around} draw:stroke=\"none\" {looks}")));
        }
        const string line = "draw:stroke=\"solid\" svg:stroke-width=\"0.3cm\" svg:stroke-color=\"#000000\"";
        const string border = "fo:border=\"0.3cm solid #000000\" fo:padding=\"0.2cm\" style:shadow=\"#808080 0.5cm 0.5cm\"";
        foreach (var (what, parent, looks) in new[] { ("a drawn picture with a line", null, line), ("a drawn picture with the border of a frame", null, border), ("a picture of the text with the line of a shape", "Graphics", line + " " + Cast("0.5cm", "0.5cm")), ("a picture of the text with a border", "Graphics", border) })
            Stand("text round " + what, "bb, zz", Text(Round($"<draw:frame draw:style-name=\"S\" {InText}>{Dot}</draw:frame>"), Shape("S", $"{Around} {looks}", parent)));
        Stand("text round a shape with a line and a shadow", "bb, zz", Text(Round(Custom("S", InText, "")), Shape("S", $"{Around} {line} {Cast("0.5cm", "0.5cm")}")));

        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        // The boxes of the pictures, as LibreOffice prints them: a border and a shadow lie within the size of the text's own.
        string Size(string? parent, string looks) => Made(parent, looks).First(e => e.Name.LocalName == "extent") is var e ? FormattableString.Invariant($"{(double)e.Attribute("cx")! / 12700:0.#} x {(double)e.Attribute("cy")! / 12700:0.#}") : "";
        Is("the box of a drawn picture with the border of a frame", "141.7 x 85", Size(null, border));
        Is("the box of a picture of the text with a border", "119.1 x 62.4", Size("Graphics", border));
        Is("the box of a picture of the text with the line of a shape", "141.7 x 85", Size("Graphics", line));

        // A picture of one pixel, 0.0265 cm wide and high: cut off by more than there is at both sides, what the one leaves up to what the other takes shows.
        string Cut(string clip) => string.Join(' ', Made("Graphics", $"fo:clip=\"rect({clip})\"").FirstOrDefault(e => e.Name.LocalName == "srcRect")?.Attributes().Select(a => a.Name.LocalName + (int)Math.Round((double)a / 1000)) ?? []);
        Is("a picture cut off at one side", "l38", Cut("0cm, 0cm, 0cm, 0.01cm"));
        Is("a picture cut off by more than its width", "l24 r24", Cut("0cm, 0.02cm, 0cm, 0.02cm"));
        Is("a picture cut off by more than its height", "t6 b43", Cut("0.025cm, 0cm, 0.015cm, 0cm"));
    }

    /// <summary>What a picture in the text with these looks becomes.</summary>
    List<XElement> Made(string? parent, string looks)
    {
        var path = Path.Combine(at, "made.fodt");
        System.IO.File.WriteAllText(path, Text(Round($"<draw:frame draw:style-name=\"S\" {InText}>{Dot}</draw:frame>"), Shape("S", $"{Around} {looks}", parent)), new UTF8Encoding(false));
        using var document = WordDocument.Open(path);
        using var package = new ZipArchive(new MemoryStream(document.ToArray()));
        using var body = package.GetEntry("word/document.xml")!.Open();
        return [.. XDocument.Load(body).Descendants()];
    }
}
