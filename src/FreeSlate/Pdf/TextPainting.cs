using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    int glyphDepth;
    (double X, double Y) previousBaseline;
    PdfFont? previousFont;
    bool previousAdvanced;
    // Where the pen stands after a letter and the space the document adds to each one.
    (double X, double Y) previousEnd;

    void RecordLetter(State s, PdfFont.Letter g, Matrix position, bool? lineStart)
    {
        // Measure perpendicular to the actual writing direction. Rise and vertical
        // origin corrections move the ink but do not change the line.
        var baseline = s.Ctm.Then(s.Text);
        bool vertical = s.Font!.Vertical;
        double x = vertical ? baseline.C : baseline.A, y = vertical ? baseline.D : baseline.B;
        double length = Math.Sqrt(x * x + y * y);
        double distance = Math.Abs((previousBaseline.X - baseline.E) * y - (previousBaseline.Y - baseline.F) * x);
        double em = Math.Abs((baseline.A * baseline.D - baseline.B * baseline.C) * s.Size * (vertical ? s.Scale : 1));
        previousBaseline = (baseline.E, baseline.F);
        // 14.8.2.6.2. Many programs only move the pen between two words. Kerning is smaller, and an accent
        // or a letter of a line that runs to the left goes back, but not far.
        double size = length * Math.Abs(s.Size * (vertical ? 1 : s.Scale));
        double moved = length == 0 ? 0 : ((baseline.E - previousEnd.X) * x + (baseline.F - previousEnd.Y) * y) / length *
            (vertical ? -Math.Sign(s.Size) : Math.Sign(s.Size * s.Scale));
        bool gap = lineStart == null && (moved > size * .15 || moved < size * -3);
        // Nobody spaces letters that far. It leads from a number to its text.
        double spacing = (Math.Abs(s.CharSpace) < .8 * Math.Abs(s.Size) ? s.CharSpace : 0) + (g.Space ? s.WordSpace : 0);
        double right = vertical ? 0 : (g.Width * s.Size + spacing) * s.Scale, up = vertical ? g.AdvanceY * s.Size + spacing : 0;
        previousEnd = (baseline.E + right * baseline.A + up * baseline.C, baseline.F + right * baseline.B + up * baseline.D);

        // Suppress an overlay when the pen returned to the origin or
        // a second face supplied the outline. A glyph without displacement
        // can legitimately be followed by the same character at that point.
        bool duplicate = lineStart == null && (previousAdvanced || previousFont != s.Font) && glyphs.Count != 0 &&
            lastLetterEnd == text.Length &&
            glyphs[^1].Text == g.Text && Math.Abs(glyphs[^1].X - position.E) < 0.0001 &&
            Math.Abs(glyphs[^1].Y - position.F) < 0.0001;
        previousFont = s.Font;
        previousAdvanced = (vertical || s.Scale != 0) &&
            (vertical ? g.AdvanceY : g.Width) * s.Size + s.CharSpace + (g.Space ? s.WordSpace : 0) != 0;
        if (!duplicate)
        {
            AddText(g.Text,lineStart ?? distance > Math.Max(em * 0.6, 2 * length),gap);
            TextAreas?.Add(text.Length,g,position,s.Font);
            lastLetterEnd = text.Length;
        }
        else TextAreas?.Again();
        glyphs.Add(new(g.Text,g.Id,position.E,position.F)
        {
            UnicodeSource = g.Source, CharacterCode = g.Code, CodeLength = g.CodeLength,
            Font = s.Font.Characteristics, FontSize = CharacterProperties.Height(position),
            AdvanceX = vertical ? g.AdvanceY * position.C : g.Width * position.A,
            AdvanceY = vertical ? g.AdvanceY * position.D : g.Width * position.B
        });
    }

    static Dict StencilParameters(Dict source, bool glyph)
    {
        var parameters = new Dict();
        foreach (var key in new[] { "LW", "LC", "LJ", "ML", "D", "Font", "FL", "SM", "SA" })
            if (source.TryGetValue(key, out var value)) parameters[key] = value;
        // 8.6.8 applies throughout a stencil's nested content. Uncoloured
        // tiles, unlike d1 glyphs, can still use their own opacity and blend.
        if (!glyph)
            foreach (var key in new[] { "RI", "OP", "op", "OPM", "HTO", "ca", "CA", "AIS", "TK", "BM", "SMask" })
                if (source.TryGetValue(key, out var value)) parameters[key] = value;
        return parameters;
    }

    void DrawProgram(State s, PdfType3 font, PdfType3.Program program, Matrix position)
    {
        if (active.Contains(program.Stream))
        {
            if (file.Validating)
                file.ContentViolation(file.Version == "2.0" ? "9.6.4" : "9.6.5", "content.glyph.recursion",
                    "A Type 3 glyph cannot invoke itself recursively.", program.Stream.Number);
            else file.Warnings.Add("Recursive Type 3 glyph invocation omitted");
            return;
        }
        if (active.Count >= 32) throw new InvalidDataException("PDF glyph nesting limit.");
        active.Add(program.Stream);
        glyphDepth++;
        try
        {
            // Text knockout operates on whole glyphs. Marks in a single
            // colour glyph may deliberately paint over one another.
            var contents = new List<VectorMark>();
            var child = s with { Ctm = position.Then(font.Transform), Text = Matrix.Identity, Line = Matrix.Identity,
                Output = contents, Backdrop = Before(s), Stencil = s.Stencil || program.Bounds != null,
                GlyphStencil = s.GlyphStencil || !s.Stencil && program.Bounds != null };
            if (program.Bounds is [var x, var y, var r, var t] && r > x && t > y)
                child = Clip(child, [new(Rect(x, y, r - x, t - y), child.Ctm)]);
            var resources = file.ProgramResources(program.Stream,page.Resources,true,font.Resources);
            Execute(file.Decode(program.Stream), child, resources, program.Stream, glyphBox: font.FontBounds, kind: "Type3");
            if (file.Validating) file.NoteType3Program(font,program.Stream,resources);
            if (contents.Count != 0)
            {
                if (contents.Count == 1 && contents[0] is not VectorGroup { ClipOnly: true }) s.Output.Add(contents[0]);
                else
                {
                    if (++marks > 1_000_000) throw new InvalidDataException("PDF mark limit.");
                    s.Output.Add(new VectorGroup(contents));
                }
            }
        }
        finally
        {
            glyphDepth--;
            active.Remove(program.Stream);
        }
    }

    readonly Dictionary<(string Path, Matrix Linear), string> strokeOutlines = [];
    int strokeCharacters;

    // 9.3.6. Pen width and dashes are in user space. A similarity transform
    // allows a scalar correction. Under shear or non-uniform scaling the outline
    // itself must be mapped into user space before constructing the stroke.
    void StrokeLetter(State s, PdfFont.Letter g, Dict resources, bool fill, VectorGeometry shape, Matrix m)
    {
        double xx = m.A * m.A + m.B * m.B, yy = m.C * m.C + m.D * m.D;
        double xy = m.A * m.C + m.B * m.D;
        if (xx > 0 && Math.Abs(xx - yy) < xx * 1e-10 && Math.Abs(xy) < xx * 1e-10)
        {
            PaintShape(s, shape, resources, fill, true, 1 / Math.Sqrt(xx), g.Text, g.Em);
            return;
        }
        var linear = m with { E = 0, F = 0 };
        if (!strokeOutlines.TryGetValue((g.Path, linear), out var path))
        {
            path = MapOutline(g.Path, linear);
            if (path.Length > 32_000_000 - strokeCharacters) throw new InvalidDataException("PDF stroke outline limit.");
            strokeCharacters += path.Length;
            strokeOutlines[(g.Path, linear)] = path;
        }
        PaintShape(s, new(path, s.Ctm.Then(Matrix.Translate(m.E, m.F))), resources, fill, true, label: g.Text);
    }

    // GlyphOutlines and PdfType1 produce absolute M/L/Q/C/Z commands in font
    // units. Consecutive commands or spaces before minus signs may be omitted.
    internal static string MapOutline(string path, Matrix m)
    {
        int i = 0;
        double Number()
        {
            while (i < path.Length && path[i] == ' ') i++;
            int start = i;
            if (i < path.Length && path[i] == '-') i++;
            while (i < path.Length && (char.IsAsciiDigit(path[i]) || path[i] == '.')) i++;
            if (!double.TryParse(path.AsSpan(start, i - start), NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                throw new InvalidDataException("Invalid PDF glyph outline.");
            return value;
        }
        var result = new StringBuilder(path.Length);
        while (i < path.Length)
        {
            if (path[i] is 'M' or 'L' or 'Q' or 'C' or 'Z')
            {
                char op = path[i++];
                result.Append(op);
                if (op == 'Z') continue;
            }
            else result.Append(' ');
            double x = Number(), y = Number();
            result.Append(N(m.A * x + m.C * y + m.E)).Append(' ').Append(N(m.B * x + m.D * y + m.F));
        }
        return result.ToString();
    }
}
