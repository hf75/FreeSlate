using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;

namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>What the cells of tables on slides stand on: the template their table names, or the usual style of shapes.</summary>
    void CellsOfSlides()
    {
        const string usual = "draw:fill=\"solid\" draw:fill-color=\"#ffe0e0\" fo:padding-left=\"0.7cm\" fo:padding-top=\"0.4cm\"";
        static string Style(string name, string looks, string letters, string parent = "") =>
            $"<style:style style:name=\"{name}\" style:family=\"table-cell\"{(parent.Length > 0 ? $" style:parent-style-name=\"{parent}\"" : "")}><loext:graphic-properties {looks}/><style:text-properties {letters}/></style:style>";
        foreach (var (what, name, defined) in new[] { ("names no template", "", false), ("names one the file has", "sand", true), ("names one it does not have", "sand", false), ("names the default one the file has", "default", true), ("names the default one it does not have", "default", false) })
        {
            // A cell with a style of its own comes first: LibreOffice passes over those behind a cell without one.
            var table = $"<draw:frame svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"24cm\" svg:height=\"3cm\"><table:table{(name.Length > 0 ? $" table:template-name=\"{name}\"" : "")}><table:table-column table:style-name=\"co\" table:number-columns-repeated=\"3\"/>"
                + $"<table:table-row table:style-name=\"ro\"><table:table-cell table:style-name=\"ce\">{P("aa")}</table:table-cell><table:table-cell>{P("bb")}</table:table-cell><table:table-cell table:style-name=\"far\">{P("cc")}</table:table-cell></table:table-row></table:table></draw:frame>";
            var file = Drawing(table, "<style:style style:name=\"co\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"8cm\"/></style:style><style:style style:name=\"ro\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"3cm\"/></style:style>"
                + Style("ce", "", "fo:font-size=\"24pt\"", "far"), Style("default", usual, "fo:font-size=\"12pt\" fo:color=\"#0000c0\"") + Style("far", "", "fo:color=\"#c00000\"", "default")
                + (defined ? $"<table:table-template table:name=\"{name}\"><table:body table:style-name=\"far\"/></table:table-template>" : ""), "presentation");
            Stand("cells of a table on a slide that " + what, "aa*, bb*, cc*", file.Replace("draw:stroke=\"none\" draw:fill=\"none\"", "draw:stroke=\"none\" draw:fill=\"none\" fo:padding-left=\"0.3cm\" fo:padding-top=\"0.2cm\""));
        }
    }

    /// <summary>How large pages are that do not say it.</summary>
    void SizesOfPages()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        foreach (var (kind, whole, half) in new[] { ("presentation", "793.7 x 446.5", "340.2 x 841.9"), ("graphics", "595.3 x 841.9", "340.2 x 841.9") })
        {
            string Size(string file)
            {
                var path = Path.Combine(at, kind == "graphics" ? "size.fodg" : "size.fodp");
                System.IO.File.WriteAllText(path, file, new UTF8Encoding(false));
                var page = PptxConverter.ToScenes(path)[0];
                return FormattableString.Invariant($"{page.Width:0.0} x {page.Height:0.0}");
            }
            var said = Drawing("", kind: kind);
            Is($"{kind}: pages without a size", whole, Size(Regex.Replace(said, "<style:page-layout .*?</style:page-layout>", "")));
            Is($"{kind}: pages that say only how wide they are", half, Size(said.Replace("fo:page-width=\"28cm\" fo:page-height=\"21cm\"", "fo:page-width=\"12cm\"")));
        }
    }

    /// <summary>Shapes and links that were changed stand in the saved file, read again, where they were shown.</summary>
    void EditedShapes()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        const string place = "svg:x=\"4cm\" svg:y=\"5cm\" svg:width=\"5cm\" svg:height=\"4cm\"";
        const string look = "fo:padding=\"0cm\" draw:textarea-vertical-align=\"middle\" ";
        var growing = Drawing(Custom("s", place, P("aaa bbb ccc ddd eee")), Shape("s", look + "fo:wrap-option=\"wrap\"", "standard"), kind: "presentation");
        var linked = Drawing(TextBox("s", place.Replace("5cm\" svg:height", "12cm\" svg:height"), P("aa <text:a xlink:type=\"simple\" xlink:href=\"https://example.org/\">" + Words("link", 6) + "</text:a> bb")),
            Shape("s", look + "draw:auto-grow-height=\"false\"", "standard"), kind: "presentation");
        var wide = Drawing(Custom("s", place.Replace("svg:width=\"5cm\"", "svg:width=\"2cm\""), P(Words("mmm", 5), "Q")), Shape("s", look + "draw:auto-grow-height=\"false\" fo:wrap-option=\"no-wrap\"", "standard") + Para("Q", "fo:text-align=\"start\"", parent: null));
        var asian = Drawing(TextBox("s", place.Replace("svg:width=\"5cm\"", "svg:width=\"15cm\""), P("\u6F22\u5B57\u6F22\u5B57", "W")), Shape("s", look, "standard") + Para("W", "", Scripts, parent: null), kind: "presentation");
        var turned = Drawing(TextBox("s", place, P("aa")), Shape("s", look, "standard"), kind: "presentation", generator: "LibreOffice/7.6.4.1$Linux_X86_64 LibreOffice_project/60$Build-1")
            .Replace("<style:paragraph-properties style:tab-stop-distance=\"1.25cm\"/>", "<style:paragraph-properties style:tab-stop-distance=\"1.25cm\" fo:text-align=\"end\" style:writing-mode=\"rl-tb\"/>");
        foreach (var (what, file, change) in new (string, string, Action<PresentationDocument, uint, DeckShape, int>)[]
        {
            ("a shape as high as its text with more of it", growing, (deck, _, _, words) => deck.Insert(words, 3, " " + Words("mmm", 12))),
            ("a shape as high as its text with less of it", growing, (deck, _, _, words) => deck.Delete(words, 3, 12)),
            ("a shape as high as its text given another place", growing, (deck, slide, shape, _) => deck.PlaceShape(slide, shape.Id, 200, 180, 110, 90)),
            ("a link parted by a new paragraph", linked, (deck, _, _, words) => deck.Insert(deck.Split(words, 14), 0, "new ")),
            ("a link cut short", linked, (deck, _, _, words) => deck.Delete(words, 10, 9)),
            ("a link with bold letters", linked, (deck, _, _, words) => deck.Format(words, 10, 6, new TextFormatting { Bold = true })),
            ("words wider than their shape in the middle of it", wide, (deck, _, _, words) => deck.Format(words, new ParagraphFormatting { Alignment = "center" })),
            ("a word typed between letters of Asia", asian, (deck, _, _, words) => deck.Insert(words, 2, " Word 12 ")),
            ("a new shape where the lines run from the right", turned, (deck, slide, _, _) => deck.AddTextBox(slide, 60, 300, 200, 50, "new words")),
        })
        {
            var ending = file.Contains("opendocument.graphics\"") ? ".fodg" : ".fodp";
            var path = Path.Combine(at, "edited" + ending);
            System.IO.File.WriteAllText(path, file, new UTF8Encoding(false));
            using var deck = PresentationDocument.Open(path);
            var slide = deck.Slides[0];
            change(deck, slide.Id, deck.Shapes(slide.Id)[0], slide.Bodies[0].Paragraphs[0]);
            var (office, again) = (Path.Combine(at, "edited.pptx"), Path.Combine(at, "edited-again" + ending));
            deck.Save(office);
            deck.Save(again);
            var (shown, read) = (Laid(office), Laid(again));
            Is(what + ", saved and read again", "as shown", shown.Count == read.Count && shown.Zip(read).All(p => p.First.Text == p.Second.Text && Math.Abs(p.First.X - p.Second.X) < 0.3 && Math.Abs(p.First.Y - p.Second.Y) < 0.3)
                ? "as shown" : Said(shown) + " but read again " + Said(read));
        }

        static List<(string Text, double X, double Y)> Laid(string file) => [.. Pieces(PptxConverter.ToScenes(file), 72.0 / 96).Select(p => (p.Text.Trim(), p.At(0).X, p.At(0).Y))];
        static string Said(List<(string Text, double X, double Y)> pieces) => string.Join(' ', pieces.Select(p => FormattableString.Invariant($"{p.Text}@{p.X:0.0}/{p.Y:0.0}")));
    }

    /// <summary>Columns whose widths the file says as shares of the text's width follow a page's changed margin at once, not only when the file is read again.</summary>
    void EditedMargins()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        var path = Path.Combine(at, "margin.fodt");
        const string columns = "<style:style style:name=\"Shared\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"false\"><style:columns fo:column-count=\"2\">"
            + "<style:column style:rel-width=\"2*\" fo:end-indent=\"0.6cm\"/><style:column style:rel-width=\"1*\"/></style:columns></style:section-properties></style:style>";
        System.IO.File.WriteAllText(path, Text(P("before") + $"<text:section text:style-name=\"Shared\" text:name=\"s\">{P(Words("word", 60))}</text:section>", columns), new UTF8Encoding(false));
        using var document = WordDocument.Open(path);
        document.Format(document.Beginning!.Value, new SectionFormatting { Left = 100, Right = 90 });
        var saved = Path.Combine(at, "margin-again.fodt");
        document.Save(saved);
        using var opened = WordDocument.Open(saved);
        var (shown, again) = (Laid(document), Laid(opened));
        Is("columns with widths of their own beside a changed margin", "as shown", shown == again ? "as shown" : "shown " + shown + " but opened again " + again);
        static string Laid(WordDocument one) => string.Join(' ', Pieces([one.Scene(0)], 1).Select(p => FormattableString.Invariant($"{p.Text}@{p.At(0).X:0.0}/{p.At(0).Y:0.0}")));
    }

    /// <summary>A word typed between letters of another script has its blanks and digits as wide as when the file is read again.</summary>
    void EditedLetters()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        var path = Path.Combine(at, "typed.fodt");
        foreach (var (what, letters) in new[] { ("letters of Asia", "\u6F22\u5B57\u6F22\u5B57"), ("Latin letters", "aabb") })
        {
            System.IO.File.WriteAllText(path, Text(P(letters, "W"), Para("W", "", Scripts)), new UTF8Encoding(false));
            using var document = WordDocument.Open(path);
            document.Insert(document.Beginning!.Value, 2, what.StartsWith('L') ? " \u6F22 \u5B57 " : " Word 12 \u2022 ");
            var saved = Path.Combine(at, "typed-again.fodt");
            document.Save(saved);
            using var opened = WordDocument.Open(saved);
            var (shown, again) = (Ends(document), Ends(opened));
            Is("a word typed between " + what, "as shown", shown == again ? "as shown" : $"shown up to {shown} but opened again up to {again}");
        }
        static string Ends(WordDocument one) => Pieces([one.Scene(0)], 1).Max(p => p.At(p.Text.Length - 1).X).ToString("0.0", CultureInfo.InvariantCulture);
    }
}
