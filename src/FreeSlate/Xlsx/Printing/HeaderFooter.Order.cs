using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// Headers and footers with letters from right to left, with characters their fonts lack, and those of sheets from right to
/// left (measured: tests/corpus/xlsx/print/r-heads):
/// <list type="bullet">
/// <item>A section reads from right to left where its first character is a Hebrew or Arabic letter, whatever the sheet's
/// direction is; its characters stand as those of cells do.</item>
/// <item>On a sheet from right to left the left section of a header with such a letter anywhere stands at the right and the
/// right one at the left; one without any keeps its sides. Sections of one line in one font stand a pixel further right,
/// the centre one 5 pixels right of the middle in place of 4 left of it, and slanted ones by their font's lean.</item>
/// </list>
/// </summary>
static partial class HeaderFooter
{
    /// <summary>The side a section stands at.</summary>
    static char Side(char where, bool mirrored) => (where, mirrored) switch { ('L', true) => 'R', ('R', true) => 'L', _ => where };

    /// <summary>Whether the sections of a header or footer change their sides; a note with such a letter is enough (measured).</summary>
    static bool Mirrored(SheetPrint print, List<(char Where, List<List<Run>> Lines)> parts) =>
        print.FromRight && (print.Boxes?.RightToLeft == true || parts.Exists(p => p.Lines.Exists(line => line.Exists(run => Bidi.HasRightToLeft(run.Text)))));

    /// <summary>The same of a header or footer as the file has it: its codes hold no letters that go from right to left.</summary>
    public static bool Mirrored(SheetPrint print, string code) => print.FromRight && (print.Boxes?.RightToLeft == true || Bidi.HasRightToLeft(code));

    /// <summary>Whether a section reads from right to left.</summary>
    static bool FromRight(List<List<Run>> lines) =>
        lines.SelectMany(line => line).FirstOrDefault(run => run.Text.AsSpan().Trim().Length > 0) is { } first && ReadingOrder.First(first.Text, false);

    /// <summary>The pieces of a run by the fonts that have its characters, all as high as the run's own font.</summary>
    static IEnumerable<Piece> Split(Piece piece, SheetPrint print)
    {
        var run = piece.Run;
        if (run.Picture != null || MissingGlyphs.None(run.Text))
            return [piece];
        var parts = MissingGlyphs.Pieces(run.Text, piece.Font.Data, run.Bold, run.Italic, print.Sheet.Workbook.Faces) ?? [(0, run.Text.Length, null)];
        return parts.Select((part, k) =>
        {
            var text = run.Text.Substring(part.Start, part.Length);
            var (font, widths) = (piece.Font, piece.Widths);
            if (part.Family is { } family)
                (font, widths) = (print.Sheet.Workbook.Faces.Font(family, 0, run.Bold, run.Italic), print.Metrics.Widths(family, 0, piece.Pixels, run.Bold, run.Italic));
            var advances = ShapedWidths.Of(text, font.Data, widths, piece.Pixels);
            return piece with { Run = run with { Text = text }, Font = font, Widths = widths, Advances = advances, Advance = advances?.Sum() ?? widths.Width(text), Lean = k == parts.Count - 1 ? piece.Lean : 0 };
        });
    }

    /// <summary>The pieces of a line in the order they are seen in from left to right, each going one way.</summary>
    static List<Piece> Seen(List<Piece> line, bool fromRight)
    {
        if (!fromRight && !line.Exists(p => ReadingOrder.Shapes(p.Run.Text)))
            return line;
        // A picture stands in a line as a letter from left to right does.
        var text = string.Concat(line.Select(p => p.Run.Picture != null ? "A" : p.Run.Text));
        var levels = ReadingOrder.Levels(text, fromRight);
        var (parts, order, at) = (new List<Piece>(), new List<byte>(), 0);
        foreach (var piece in line)
        {
            if (piece.Run.Picture != null || piece.Run.Text.Length == 0)
            {
                parts.Add(piece);
                order.Add(piece.Run.Picture != null ? levels[at] : (byte)(fromRight ? 1 : 0));
                at += piece.Run.Picture != null ? 1 : 0;
                continue;
            }
            var own = piece.Advances ?? [.. Enumerable.Range(0, piece.Run.Text.Length).Select(i => Wide(piece, i))];
            for (var from = 0; from < own.Length;)
            {
                var to = from + 1;
                while (to < own.Length && levels[at + to] == levels[at + from])
                    to++;
                parts.Add(piece with
                {
                    Run = piece.Run with { Text = piece.Run.Text[from..to] }, Advances = own[from..to], Advance = own[from..to].Sum(), FromRight = levels[at + from] % 2 == 1,
                    Lean = to == own.Length ? piece.Lean : 0,
                });
                order.Add(levels[at + from]);
                from = to;
            }
            at += own.Length;
        }
        return Bidi.Reorder(order).Select(k => parts[k]).ToList();
    }

    /// <summary>The width of the character of a piece at a place, the second half of a pair none.</summary>
    static int Wide(Piece piece, int at)
    {
        var text = piece.Run.Text;
        if (char.IsLowSurrogate(text[at]) && at > 0 && char.IsHighSurrogate(text[at - 1]))
            return 0;
        return char.IsHighSurrogate(text[at]) && at + 1 < text.Length && char.IsLowSurrogate(text[at + 1]) ? piece.Widths.Width(char.ConvertToUtf32(text[at], text[at + 1])) : piece.Widths.Width(text[at]);
    }

    /// <summary>A piece's text, its characters as wide as they are in it.</summary>
    static TextItem Item(Piece piece, double x, double baseline)
    {
        var (run, own) = (piece.Run, piece.Advances!);
        var positions = new double[own.Length + 1];
        var at = 0;
        for (var k = 0; k < own.Length; k++)
        {
            at += own[k];
            positions[k] = (piece.FromRight ? piece.Advance - at : at - own[k]) * Pt;
        }
        positions[^1] = piece.FromRight ? 0 : at * Pt;
        return new TextItem(run.Text, x * Pt, positions, baseline * Pt, piece.Font.Data, piece.Pixels * Pt, run.Color)
        {
            Bold = run.Bold, Italic = run.Italic, Width = piece.Advance * Pt, Features = SheetPainter.Plain, RightToLeft = piece.FromRight, Placed = true,
        };
    }
}
