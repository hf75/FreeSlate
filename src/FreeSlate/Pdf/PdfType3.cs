using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>ISO 32000-1, 9.6.5. Type 3 glyphs are independent PDF programs in glyph space.
/// Cache the declaration, never the rendered glyph, since it inherits the caller's graphics state.</summary>
sealed class PdfType3(PdfFile file, Dict font)
{
    public sealed record Program(Dict Stream, double Width, double[]? Bounds, bool Declared = true);
    readonly Dictionary<Dict, Program> programs = [];
    readonly Dict? procedures = file.Dictionary(font.Get("CharProcs"));
    readonly int first = (int)file.Num(font.Get("FirstChar"));
    readonly int last = (int)file.Num(font.Get("LastChar"), 255);
    internal Dict Definition => font;
    public readonly double[] FontBounds = file.Numbers(font.Get("FontBBox"));
    public readonly Dict? Resources = file.Dictionary(font.Get("Resources"));
    public readonly Matrix Transform = file.Numbers(font.Get("FontMatrix")) is [var a, var b, var c, var d, var e, var f]
        ? new(a, b, c, d, e, f) : Matrix.Scale(.001, .001);

    public double Width(int code, string? name, Dictionary<int, double> widths)
    {
        if (code < first || code > last) return 0;
        // Widths is authoritative. Recover missing entries from the glyph declaration.
        return (widths.TryGetValue(code, out var value) ? value : Lookup(name)?.Width ?? 0) * Transform.A;
    }

    public Program? Lookup(string? name)
    {
        if (name == null || file.Dictionary(procedures?.Get(name)) is not { Stream: not null } stream) return null;
        if (programs.TryGetValue(stream, out var known)) return known;
        var lex = new Lexer(file.Decode(stream));
        Span<double> numbers = stackalloc double[6];
        int count = 0;
        while (true)
        {
            lex.Skip();
            if (lex.Peek < 0) break;
            object? operand = lex.Read(false);
            if (operand is double value && count < numbers.Length) numbers[count++] = value;
            else
            {
                if (operand is Keyword { Value: "d0" } && count == 2)
                    return programs[stream] = new(stream, numbers[0], null);
                if (operand is Keyword { Value: "d1" } && count == 6)
                    return programs[stream] = new(stream, numbers[0], numbers[2..].ToArray());
                break;
            }
        }
        // Preserve the artwork in malformed files which omit the required first operator.
        if (!file.Validating && file.Warnings.Count < 256) file.Warnings.Add("Missing Type 3 glyph declaration");
        return programs[stream] = new(stream, 0, null, false);
    }
}
