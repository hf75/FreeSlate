using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

// ISO 32000 §9.6 and §9.8. A substitute may have the right character
// but different side bearings and advance. Synthesize the ink bounds
// only when independent standard metrics agree with the requested width.
static class StandardGlyphFit
{
    readonly record struct Box(short Advance, short Left, short Bottom, short Right, short Top);
    static readonly Lazy<Dictionary<(string,string),Box>> boxes = new(ReadBoxes);

    static Dictionary<(string,string),Box> ReadBoxes()
    {
        // Numeric AFM measurements only. See Adobe-AFM-NOTICE.txt and standard_ink.py.
        using var data = typeof(StandardGlyphFit).Assembly.GetManifestResourceStream("PdfCoreGlyphBoxes.bin")
            ?? throw new InvalidDataException("Missing core glyph measurements.");
        using var reader = new BinaryReader(data);
        if (!reader.ReadBytes(4).AsSpan().SequenceEqual("FSB1"u8))
            throw new InvalidDataException("Invalid core glyph measurements.");
        Dictionary<(string,string),Box> result = [];
        for (int i = 0; i < 14; i++)
        {
            string face = reader.ReadString();
            for (int n = reader.ReadUInt16(); n > 0; n--)
            {
                string name = reader.ReadString();
                result.Add((face,name), new(reader.ReadInt16(),reader.ReadInt16(),reader.ReadInt16(),
                    reader.ReadInt16(),reader.ReadInt16()));
            }
        }
        return result;
    }

    // Only the Latin standard families and their known metric equivalents
    // have interchangeable style names here. Never infer one from a generic
    // system fallback, a partial font name or an arbitrary font descriptor.
    internal static string? Equivalent(string name) => name switch
    {
        "Arial" or "ArialMT" => "Helvetica",
        "Arial,Bold" or "Arial-BoldMT" => "Helvetica-Bold",
        "Arial,Italic" or "Arial-ItalicMT" => "Helvetica-Oblique",
        "Arial,BoldItalic" or "Arial-BoldItalicMT" => "Helvetica-BoldOblique",
        "TimesNewRoman" or "TimesNewRomanPSMT" => "Times-Roman",
        "TimesNewRoman,Bold" or "TimesNewRomanPS-BoldMT" => "Times-Bold",
        "TimesNewRoman,Italic" or "TimesNewRomanPS-ItalicMT" => "Times-Italic",
        "TimesNewRoman,BoldItalic" or "TimesNewRomanPS-BoldItalicMT" => "Times-BoldItalic",
        _ => null
    };

    internal static Matrix? For(string model, string name, FontData face, uint glyph, double width)
    {
        if (face.UnitsPerEm <= 0 || !double.IsFinite(width) || width <= 0) return null;
        double unit = face.UnitsPerEm / 1000.0;
        if (Math.Abs(width - face.GlyphAdvance(glyph) / unit) <= 1.000001 ||
            !boxes.Value.TryGetValue((model,name),out var box) ||
            Math.Abs(box.Advance - width) > 1.000001 ||
            box.Advance != PdfFontTables.StandardWidth(model,name)) return null;

        var ink = face.GlyphBox(glyph);
        if (ink.Right <= ink.Left || ink.Top <= ink.Bottom || box.Right <= box.Left || box.Top <= box.Bottom)
            return null;
        double sx = (box.Right - box.Left) * unit / ((double)ink.Right - ink.Left);
        double sy = (box.Top - box.Bottom) * unit / ((double)ink.Top - ink.Bottom);
        // Reject extreme stretching and degenerate outlines. Paths use a
        // downwards y axis, while both stored boxes are in font coordinates.
        if (sx is < 0.25 or > 4 || sy is < 0.25 or > 4 || face.Outline(glyph).Length == 0) return null;
        return new Matrix(sx,0,0,sy,box.Left * unit - ink.Left * sx,ink.Top * sy - box.Top * unit);
    }
}
