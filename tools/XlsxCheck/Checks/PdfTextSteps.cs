using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Pdf;
using FreeSlate.Skia;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>
/// The text readers of our PDF files find, search and copy where the letters do not say it themselves: one letter for several characters
/// (ligatures), the forms letters take beside each other in Arabic, the spaces large letters of slides are drawn without, brackets of
/// equations stretched or made of parts. And what glows or is blurred takes a picture as large as itself.
/// </summary>
public sealed class PdfTextSteps : SmallSteps
{
    public override string Name => "pdftext";

    public override void Run(string folder)
    {
        string Read(byte[] file, bool deck)
        {
            var path = Path.Combine(folder, deck ? "text.pptx" : "text.docx");
            File.WriteAllBytes(path, file);
            using var pdf = new MemoryStream();
            if (deck)
                PdfExport.FromPptx(path, pdf);
            else
                PdfExport.FromDocx(path, pdf);
            pdf.Position = 0;
            using var document = PdfDocument.Open(pdf);
            return string.Join(' ', document.ReadPage(1).Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        }
        string Word(string text, string font, string more = "") => Read(VariableFontSteps.Document($"<w:p><w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:cs=\"{font}\"/>{more}</w:rPr><w:t>{text}</w:t></w:r></w:p>"), deck: false);
        // Calibri has a letter of its own for "tti", "ffi" and "ffl", Cambria for "fi"; none of them is a character.
        const string joined = "Formatting affluent offices at first";
        foreach (var font in new[] { "Calibri", "Cambria", "Arial" })
            Is("letters joined in " + font, joined, Word(joined, font, "<w14:ligatures w14:val=\"all\"/>"));
        // Fonts of signs have codes of their own. The usual bullets are the characters other fonts have for them, as in Word's files, the others stay codes.
        Is("a bullet of Symbol", "\u2022", Word("\uF0B7", "Symbol"));
        Is("the same as a document may have it", "\u2022", Word("\u00B7", "Symbol"));
        Is("signs of Wingdings", "\u27A2\u2713\uF0FB", Word("\uF0D8\uF0FC\uF0FB", "Wingdings"));
        // The letters themselves, not the forms they take beside each other; in which order a reader gives them is its own matter.
        string Signs(string text) => string.Concat(text.Where(c => !char.IsWhiteSpace(c)).Order());
        Is("Arabic letters", Signs("كتاب جديد"), Signs(Word("كتاب جديد", "Arial", "<w:rtl/>")));

        string Runs(int size, params string[] runs) => Read(VariableFontSteps.Slide("<a:p>" + string.Concat(runs.Select((r, i) => $"<a:r><a:rPr lang=\"en-US\" sz=\"{100 * size}\"><a:solidFill>"
            + $"<a:srgbClr val=\"{(i % 2 == 0 ? "000000" : "C00000")}\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>{r}</a:t></a:r>")) + "</a:p>"), deck: true);
        // Large letters are drawn without their spaces, which have no outlines.
        foreach (var size in new[] { 12, 32 })
            Is($"words of a slide of {size} points", "One and two of it", Runs(size, "One ", "and two ", "of it"));
        // Letters from the right stand as they are drawn, the last of a word first, in one piece: the space behind a word is before all of them.
        foreach (var size in new[] { 12, 32 })
            Is($"a Hebrew word of a slide of {size} points", "\u05DC\u05D1\u05D0", Runs(size, "\u05D0\u05D1\u05DC "));

        // Brackets around a fraction are other letters than those of a line, around a matrix of ten rows they are made of parts.
        string Equation(string inside) => Read(VariableFontSteps.Document($"<w:p><m:oMathPara><m:oMath><m:d><m:e>{inside}</m:e></m:d></m:oMath></m:oMathPara></w:p>"), deck: false);
        const string digit = "<m:r><m:t>1</m:t></m:r>";
        Is("brackets around a fraction", "()11", Signs(Equation($"<m:f><m:num>{digit}</m:num><m:den>{digit}</m:den></m:f>")));
        Is("brackets around ten rows", "()1111111111", Signs(Equation($"<m:m>{string.Concat(Enumerable.Repeat($"<m:mr><m:e>{digit}</m:e></m:mr>", 10))}</m:m>")));

        // What a filter is on, drawn by itself in the middle of a large page.
        foreach (var drawn in new[] { "<text x=\"500\" y=\"500\" font-size=\"12\" filter=\"url(#f)\">1.5</text>", "<use href=\"#t\" filter=\"url(#f)\"/>",
            "<path d=\"M500 500H520V510H500Z\" filter=\"url(#f)\"/>", "<g filter=\"url(#f)\"><path d=\"M500 500H520V510H500Z\"/></g>" })
        {
            using var pdf = new MemoryStream();
            using (var document = SKDocument.CreatePdf(pdf))
            using (var picture = SvgDrawing.Fragment("<defs><filter id=\"f\"><feGaussianBlur stdDeviation=\"2\"/></filter><g id=\"t\"><text x=\"500\" y=\"500\" font-size=\"12\">1.5</text></g></defs>" + drawn))
            {
                document.BeginPage(1000, 1000).DrawPicture(picture);
                document.EndPage();
            }
            var wide = Regex.Matches(Encoding.Latin1.GetString(pdf.ToArray()), @"/Width (\d+)").Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).Order().ToList();
            Is("a picture for " + drawn[..5], "True", (wide is [> 10, ..] && wide[^1] < 400).ToString());
        }
    }
}
