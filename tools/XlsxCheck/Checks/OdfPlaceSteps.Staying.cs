namespace XlsxCheck.Checks;

/// <summary>
/// Frames at the end of a page that leave no room for the text of their own paragraph: LibreOffice leaves them where the paragraph begins and goes on with
/// the text alone on the next page, but takes them along with what is kept together.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    const string AtParagraph = "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" " + Bare;

    /// <summary>A frame of a height in points at a paragraph, <paramref name="down"/> points below its beginning.</summary>
    static string High(double height, string word = "fra", double down = 0, string style = "fr", string at = "paragraph", string width = "17cm") =>
        TextBox(style, $"text:anchor-type=\"{at}\" svg:x=\"0cm\" svg:y=\"{Pt(down)}\" svg:width=\"{width}\" svg:height=\"{Pt(height)}\"", P(word));

    static string Pt(double points) => points.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + "pt";

    /// <summary>A text on low pages: so many lines, 89 pt of the page left below ten of them, then what is given and two more paragraphs.</summary>
    static string AtTheEnd(string body, int lines = 10, string more = "", string cells = "") => Text(Many('l', lines) + body + P("n1") + P("n2"),
        Shape("fr", "style:wrap=\"none\" " + AtParagraph, "Frame") + Shape("beside", "style:wrap=\"parallel\" " + AtParagraph, "Frame") + Shape("over", "style:wrap=\"run-through\" " + AtParagraph, "Frame")
            + Shape("apart", "style:wrap=\"none\" fo:margin-bottom=\"10pt\" " + AtParagraph, "Frame") + Shape("within", "style:wrap=\"none\" style:flow-with-text=\"true\" " + AtParagraph, "Frame")
            + Para("Kept", "fo:keep-with-next=\"always\"") + Para("Whole", "fo:keep-together=\"always\"") + Para("Two", "fo:orphans=\"2\" fo:widows=\"2\"") + Para("Apart", "fo:margin-top=\"8pt\" fo:margin-bottom=\"20pt\"")
            + Para("Boxed", "fo:border=\"1pt solid #ff0000\" fo:padding=\"2pt\"") + Para("New", "fo:break-before=\"page\"") + ListStyle("Num", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1cm", "-0.6cm"), ""))
            + "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\"/></style:style>"
            + $"<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0cm\" fo:border=\"none\" {cells}/></style:style>"
            + "<style:style style:name=\"One\" style:family=\"table-row\"><style:table-row-properties fo:keep-together=\"always\"/></style:style>"
            + "<style:style style:name=\"Two\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"true\"><style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"/></style:section-properties></style:style>"
            + more + Layout("low", "2cm", "2cm"), Shape("Frame", ""), masters: Masters(Master("Standard", "low")));

    /// <summary>What stays on the page and what goes on.</summary>
    void FramesThatStay()
    {
        Stand("a frame that leaves room for its text", "l9, fra, wrd, 2:n1", AtTheEnd(P(High(70) + "wrd")));
        Stand("a frame that leaves no room for its text", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(82) + "wrd")));
        Stand("a frame too high for the rest of the page", "l9, 2:fra, 2:wrd, 2:n1", AtTheEnd(P(High(92) + "wrd")));
        Stand("a frame whose margin finds no room", "l9, 2:fra, 2:wrd, 2:n1", AtTheEnd(P(High(82, style: "apart") + "wrd")));
        Stand("a frame below the beginning of its paragraph", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(72, down: 10) + "wrd")));
        Stand("a frame below the first line of its paragraph", "l9, wrd, fra, 2:n1", AtTheEnd(P(High(68, down: 14) + "wrd")));
        Stand("a frame that text could stand beside, but as wide as the text", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(82, style: "beside") + "wrd")));
        Stand("two frames, the second beyond the page's end", "l9, fra, frb, 2:wrd, 2:n1", AtTheEnd(P(High(50) + High(50, "frb", 50) + "wrd")));
        Stand("a frame that text runs through stays beside it", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(82) + High(20, "frb", 10, "over") + "wrd")));
        Stand("a frame at an empty paragraph", "l9, fra, 2:n1, 2:n2", AtTheEnd(P(High(82))));
        Stand("a frame at an empty paragraph with distances", "l9, fra, 2:n1, 2:n2", AtTheEnd(P(High(82), "Apart")));
        Stand("a frame at a paragraph with distances", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(82) + "wrd", "Apart")));
        Stand("a frame at a list item", "l9, fra, 2:1, 2:wrd, 2:n1", AtTheEnd(Items("Num", P(High(82) + "wrd"))));
        Stand("a frame at a paragraph with lines around it", "l9, fra, 2:wrd, 2:n1", AtTheEnd(P(High(78) + "wrd", "Boxed")));
        Stand("a frame at a letter", "l9, 2:fra, 2:wrd, 2:n1", AtTheEnd(P(High(82, at: "char") + "wrd")));
        Stand("a frame at a letter of an empty paragraph", "l9, fra, 2:n1", AtTheEnd(P(High(82, at: "char"))));
        Stand("the next paragraph's frame", "l9, fra, 2:n0, 2:frb, 2:n1", AtTheEnd(P(High(82)) + P("n0") + P(High(30, "frb"))));

        var lines = "wrd" + Break + "x1" + Break + "x2" + Break + "x3";
        Stand("a frame above several lines", "l9, fra, 2:wrd, 2:x3, 2:n1", AtTheEnd(P(High(82) + lines)));
        Stand("a frame between the lines", "l9, wrd, fra, 2:x1, 2:x3", AtTheEnd(P(High(68, down: 14) + lines)));
        Stand("a frame between lines that keep two together", "l9, 2:wrd, 2:fra, 2:x1, 2:x3", AtTheEnd(P(High(68, down: 14) + lines, "Two")));
        Stand("a frame with room for one line that does not stand alone", "l9, fra, 2:wrd, 2:x3", AtTheEnd(P(High(70) + lines, "Two")));
        Stand("a frame at lines that stay together", "l9, 2:fra, 2:wrd, 2:x3", AtTheEnd(P(High(60) + lines, "Whole")));

        Stand("a picture and what is kept with it", "l9, 2:fra, 2:wrd, 2:cap", AtTheEnd(P(High(82) + "wrd", "Kept") + P("cap")));
        Stand("a picture alone and what is kept with it", "l9, 2:fra, 2:cap, 2:n1", AtTheEnd(P(High(82), "Kept") + P("cap")));
        Stand("a picture alone whose own line has room and what is kept with it", "l9, 2:fra, 2:cap, 2:n1", AtTheEnd(P(High(70), "Kept") + P("cap")));
        Stand("a heading before a frame and its text", "l9, 2:hea, 2:fra, 2:wrd", AtTheEnd(P("hea", "Kept") + P(High(70) + "wrd")));
        Stand("a heading before a frame alone", "l9, hea, fra, 2:n1", AtTheEnd(P("hea", "Kept") + P(High(70))));

        Stand("a frame as high as the page", "fra, 2:wrd, 2:n1", AtTheEnd(P(High(222) + "wrd"), 0));
        Stand("a frame as high as the page at lines that stay together", "fra, 2:wrd, 2:x3, 2:n1", AtTheEnd(P(High(222) + lines, "Whole"), 0));
        Stand("a frame as high as the page on a page that begins with it", "l2, 2:fra, 3:wrd, 3:n1", AtTheEnd(P(High(222) + "wrd", "New"), 3));
        Stand("a frame in a column", "l9, fra, wrd, n0", AtTheEnd("<text:section text:style-name=\"Two\" text:name=\"s\">" + P(High(82, width: "8cm") + "wrd") + P("n0") + "</text:section>"));
        foreach (var (what, width) in new[] { ("as wide as the text", "17cm"), ("a twip narrower than the text", "16.997cm") })
            Stand("empty lines beside a frame " + what, "fra, wrb, n1", AtTheEnd(P(High(60, style: "beside", width: width)) + P("") + P("") + P("wrb"), 2));
    }

    /// <summary>The same in the cells of rows that a page's end cuts.</summary>
    void FramesThatStayInCells()
    {
        static string Row(string style, params string[] cells) => $"<table:table-row{(style.Length > 0 ? $" table:style-name=\"{style}\"" : "")}>{string.Concat(cells.Select(c => $"<table:table-cell table:style-name=\"C\">{c}</table:table-cell>"))}</table:table-row>";
        static string Table(int columns, params string[] rows) => $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"{columns}\"/>{string.Concat(rows)}</table:table>";
        foreach (var (way, style) in new[] { ("", "fr"), (", kept within it", "within") })
        {
            string At(double height, string word = "fra", string at = "paragraph") => High(height, word, 0, style, at, "7cm");
            Stand("a frame and its text in a cell" + way, "l9, fra, 2:wrd, 2:n1", AtTheEnd(Table(1, Row("", P(At(82) + "wrd")))));
            Stand("a frame alone in a cell" + way, "l9, 2:fra, 2:n1", AtTheEnd(Table(1, Row("", P(At(82))))));
            Stand("a frame alone in a cell beside a longer one" + way, "l9, fra, ca0, 2:ca9, 2:n1", AtTheEnd(Table(2, Row("", P(At(82)), string.Concat(Enumerable.Range(0, 10).Select(n => P("ca" + n)))))));
            Stand("a frame too high for the page and its text in a cell" + way, way.Length == 0 ? "l9, fra, 2:wrd, 2:n1" : "l9, 2:fra, 2:wrd, 2:n1", AtTheEnd(Table(1, Row("", P(At(92) + "wrd")))));
            Stand("a frame too high for the page alone in a cell beside a longer one" + way, way.Length == 0 ? "l9, 2:fra, 2:ca0, 2:ca9" : "l9, fra, ca0, 2:ca9", AtTheEnd(Table(2, Row("", P(At(92)), string.Concat(Enumerable.Range(0, 10).Select(n => P("ca" + n)))))));
            Stand("a frame in a cell of a row that may not split" + way, "l9, 2:fra, 2:wrd, 2:n1", AtTheEnd(Table(1, Row("One", P(At(82) + "wrd")))));
            Stand("a frame at a letter in a cell" + way, "l9, hea, 2:fra, 2:wrd", AtTheEnd(Table(1, Row("", P("hea") + P(At(68, at: "char") + "wrd")))));
            Stand("a frame behind other text of a cell" + way, "l9, hea, fra, 2:wrd", AtTheEnd(Table(1, Row("", P("hea") + P(At(68) + "wrd")))));
            Stand("a frame too high behind other text of a cell" + way, "l9, hea, 2:fra, 2:wrd", AtTheEnd(Table(1, Row("", P("hea") + P(At(80) + "wrd")))));
            Stand("cells with a frame on a new page" + way, "l9, ca1, 2:fra, 2:ca2, 2:frb, 2:n1", AtTheEnd(Table(1, Row("", P("ca0") + P("ca1")), Row("", P(At(66))), Row("", P("ca2") + P(At(30, "frb"))))));
        }
    }

    /// <summary>Frames that stand higher than their paragraph and pictures that stand higher than its text, at the beginning of a cell and of a frame.</summary>
    void FramesAboveTheirText()
    {
        static string Table(string cell) => $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/><table:table-row><table:table-cell table:style-name=\"C\">{cell}</table:table-cell></table:table-row></table:table>";
        foreach (var down in new[] { -6.0, 6 })
        {
            var at = P(High(40, down: down, width: "4cm") + "wrd", "Apart") + P("ca2");
            var style = Shape("pic", "style:wrap=\"none\" " + AtParagraph.Replace("vertical-rel=\"paragraph\"", "vertical-rel=\"paragraph-content\"", StringComparison.Ordinal), "Frame");
            var (sign, picture) = (down < 0 ? "above" : "below", P(Drawn("pic", $"text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"{Pt(down)}\" svg:width=\"4cm\" svg:height=\"40pt\"") + "wrd", "Apart") + P("ca2"));
            Stand($"a frame {sign} the beginning of a cell", "l1, fra, wrd, ca2, n1", AtTheEnd(Table(at), 2));
            Stand($"a picture {sign} the beginning of a cell", "l1, wrd, ca2, n1", AtTheEnd(Table(picture), 2, style));
            Stand($"a frame {sign} the beginning of a frame's text", "l1, fra, wrd, ca2, n1", AtTheEnd(P(TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"8cm\" svg:height=\"4cm\"", at)), 2));
            Stand($"a picture {sign} the beginning of a frame's text", "l1, wrd, ca2, n1", AtTheEnd(P(TextBox("fr", "text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"8cm\" svg:height=\"4cm\"", picture)), 2, style));
            Stand($"a picture {sign} the beginning of the text of a frame in the line", "l1, wrd, ca2, n1", AtTheEnd(P(TextBox("fr", "text:anchor-type=\"as-char\" svg:width=\"8cm\" svg:height=\"4cm\"", picture)), 2, style));
        }
    }

    /// <summary>A frame with a picture.</summary>
    static string Drawn(string style, string place) => $"<draw:frame draw:style-name=\"{style}\" {place}>{Dot}</draw:frame>";
}
