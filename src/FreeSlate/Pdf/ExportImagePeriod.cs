using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Skia puts an image's Y reflection in both the cell and the pattern
    // matrix. Although the two reflections cancel geometrically, a reader
    // may use opposite edge pixels to fit a fractional period. Restore the
    // original grid of a single, full-period image. A whole-cell
    // change of origin is immaterial for this gapless periodic pattern.
    Dict? ExportImagePeriod(int number, int start, int end, bool modern)
    {
        if (end-start > 8192) return null;
        var probe = new Lexer(data,start) { End = end };
        if (!probe.Take("<<"u8) || !probe.Take("/Type"u8) || !probe.Take("/Pattern"u8) ||
            Dictionary(new Reference(number,0)) is not { Stream:not null } d ||
            d.Get("PatternType") is not 1.0 || d.Get("PaintType") is not 1.0 ||
            d.Get("Resources") is not Dict resources || resources.Get("XObject") is not Dict { Count:1 } objects ||
            Dictionary(objects.Values.First()) is not { Stream:not null } image || Name(image.Get("Subtype")) != "Image" ||
            Numbers(d.Get("BBox")) is not [var left,var bottom,var right,var top] ||
            d.Get("XStep") is not double width || d.Get("YStep") is not double height || width <= 0 || height <= 0 ||
            (float)(left+width) != (float)right || (float)(bottom+height) != (float)top ||
            Numbers(d.Get("Matrix")) is not [var a,var b,var c,var vertical,var x,var y] || a*vertical-b*c == 0)
            return null;
        byte[] raw = Decode(d);
        var program = new Lexer(raw);
        if (!program.Take("q"u8) || program.Read(false) is not double w || w != width ||
            program.Read(false) is not 0.0 || program.Read(false) is not 0.0 ||
            program.Read(false) is not double h || h != -height || program.Read(false) is not double dx ||
            (float)dx != (float)left || program.Read(false) is not double dy ||
            (float)dy != (float)top || !program.Take("cm"u8)) return null;
        int rest = program.Position;
        if (!program.Take("0"u8) || !program.Take("0"u8) || !program.Take("0"u8) || !program.Take("RG"u8) ||
            !program.Take("0"u8) || !program.Take("0"u8) || !program.Take("0"u8) || !program.Take("rg"u8) ||
            program.Read(false) is not string || !program.Take("gs"u8) || program.Read(false) is not string name ||
            !objects.ContainsKey(name) || !program.Take("Do"u8) || !program.Take("Q"u8)) return null;
        program.Skip();
        if (program.Peek >= 0) return null;

        var copy = ObjectPlan.Copy(d,"Length","Filter","DecodeParms","DL");
        var first = Encoding.ASCII.GetBytes($"q\n{NumberText(width)} 0 0 {NumberText(height)} 0 0 cm");
        copy.Stream = [..first,..raw.AsSpan(rest)];
        // The backend writes single precision operands. Round the
        // recomposed origin once at the same precision to avoid a new
        // subpixel displacement when it split an integral translation.
        double tx = (float)(x+a*left+c*top);
        double ty = (float)(y+b*left+vertical*top);
        if (!double.IsFinite(tx) || !double.IsFinite(ty)) return null;
        copy["BBox"] = new object?[] { 0,0,width,height };
        copy["Matrix"] = new object?[] { a,b,-c,-vertical,tx,ty };
        if (modern) copy["Resources"] = ObjectPlan.Copy(resources,"ProcSet");
        return copy;
    }
}
