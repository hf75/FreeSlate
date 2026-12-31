using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>What stands on slides in <see cref="OdfWrittenSteps"/>.</summary>
public sealed partial class OdfWrittenSteps
{
    /// <summary>Saves a deck whose first slide holds the shapes given as an OpenDocument presentation, checks that it is read again as what it was, and gives its parts.</summary>
    Written Slide(string what, string shapes)
    {
        const string part = "ppt/slides/slide1.xml";
        var (deck, slides, again) = (Path.Combine(at, $"{++number}.pptx"), Path.Combine(at, $"{number}.odp"), Path.Combine(at, $"{number}-again.odp"));
        System.IO.File.Copy(Path.Combine(Repo.Root, "tests", "corpus", "pptx", "generated", "text-basic.pptx"), deck);
        using (var package = ZipFile.Open(deck, ZipArchiveMode.Update))
        {
            package.GetEntry(part)!.Delete();
            using var into = new StreamWriter(package.CreateEntry(part).Open());
            into.Write($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><p:sld {Spaces} xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>");
        }
        using (var document = PresentationDocument.Open(deck))
            document.Save(slides);
        string Again() => Difference([PptxConverter.ToScenes(deck)[0]], [PptxConverter.ToScenes(slides)[0]], 72.0 / 96);
        // Between the two a second may begin, which times show.
        Is(what + ", read again", "alike", Again() is "alike" ? "alike" : Again());
        using (var document = PresentationDocument.Open(slides))
        {
            document.Save(again);
            Is(what + ", saved without a change", true, System.IO.File.ReadAllBytes(slides).AsSpan().SequenceEqual(System.IO.File.ReadAllBytes(again)));
        }
        using var made = ZipFile.OpenRead(slides);
        XElement Part(string name)
        {
            using var stream = made.GetEntry(name)!.Open();
            return XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root!;
        }
        return new(Part("content.xml"), Part("styles.xml"), Part("settings.xml"));
    }

    /// <summary>A shape with words, its place and size in points.</summary>
    static string Box(double x, double y, double wide, double high, string words, string body = "<a:bodyPr wrap=\"square\"/>") => FormattableString.Invariant($"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"s\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"{x * 12700:0}\" y=\"{y * 12700:0}\"/>")
        + FormattableString.Invariant($"<a:ext cx=\"{wide * 12700:0}\" cy=\"{high * 12700:0}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody>{body}<a:lstStyle/>{words}</p:txBody></p:sp>");

    static string Said(string text, string looks = "", int size = 1800) => $"<a:p><a:pPr>{looks}</a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"{size}\"/><a:t>{text}</a:t></a:r></a:p>";

    /// <summary>Words of cells: what turns them, on which side they stand, and what keeps them from the cell's edges.</summary>
    void CellsOfSlides()
    {
        static string Cell(string text, string looks) => $"<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{Said(text)}</a:txBody><a:tcPr {looks}/></a:tc>";
        static string Row(params string[] cells) => $"<a:tr h=\"1270000\">{string.Concat(cells)}</a:tr>";
        var made = Slide("words of cells", "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"2\" name=\"t\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"635000\" y=\"635000\"/><a:ext cx=\"3810000\" cy=\"2540000\"/></p:xfrm>"
            + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w=\"1270000\"/><a:gridCol w=\"1270000\"/><a:gridCol w=\"1270000\"/></a:tblGrid>"
            + Row(Cell("aa", "marL=\"127000\" marT=\"63500\" marR=\"25400\" marB=\"38100\""), Cell("bb", "anchor=\"ctr\""), Cell("cc", "anchor=\"b\""))
            + Row(Cell("dd", "vert=\"vert270\" marL=\"127000\" marT=\"63500\" marR=\"25400\" marB=\"38100\""), Cell("ee", "vert=\"vert\" anchor=\"ctr\""), Cell("ff", "vert=\"vert270\" anchor=\"b\"")) + "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
        foreach (var word in new[] { "aa", "bb", "cc", "dd", "ee", "ff" })
        {
            Says($"words of the cell {word}", made.Looks(word, "table:table-cell", "style:table-cell-properties", "style:rotation-angle"),
                made.Looks(word, "table:table-cell", "style:graphic-properties", "fo:padding-left", "fo:padding-top", "fo:padding-right", "fo:padding-bottom", "draw:textarea-vertical-align", "draw:textarea-horizontal-align"),
                made.Looks(word, "table:table-cell", "style:paragraph-properties", "style:font-independent-line-spacing"));
        }
    }

    /// <summary>Dates and times: LibreOffice shows only the forms it knows, this engine reads the kind of field again.</summary>
    void DatesOfSlides()
    {
        static string Field(int kind) => $"<a:p><a:fld id=\"{{B2A1F1C0-0000-4000-8000-0000000000{kind:00}}}\" type=\"datetime{kind}\"><a:rPr lang=\"en-US\" sz=\"1200\"/><a:t>old</a:t></a:fld></a:p>";
        var made = Slide("dates and times", Box(50, 50, 400, 300, string.Concat(Enumerable.Range(1, 13).Select(Field))));
        Says("dates and times", made.Said("text:date", "style:data-style-name", "a:type"), made.Said("text:time", "style:data-style-name", "a:type"));
        Says("forms of dates", made.Forms("number:date-style"), made.Forms("number:time-style"));
    }

    /// <summary>On which side digits stand behind Arabic letters goes by the language of their run, which the file keeps.</summary>
    void DigitsOfSlides()
    {
        static string Run(string text, string language) => $"<a:r><a:rPr lang=\"{language}\" sz=\"1800\"/><a:t>{text}</a:t></a:r>";
        foreach (var (what, looks) in new[] { ("", "rtl=\"1\""), (" in a line from left to right", "") })
            Slide("digits behind Arabic letters" + what, Box(50, 50, 400, 100, $"<a:p><a:pPr {looks}/>{Run("\u0645\u0631\u062D\u0628\u0627 2024 ", "ar-AE")}{Run("Point ", "de-DE")}{Run("\u0645\u0631 12", "ar-AE")}</a:p>"));
    }

    /// <summary>Numbers as wide as Asian letters: LibreOffice knows them without a sign behind them, which is said apart.</summary>
    void NumbersOfSlides()
    {
        foreach (var (what, kind) in new[] { ("full-width numbers", "arabicDbPlain"), ("full-width numbers with a period", "arabicDbPeriod") })
        {
            var looks = $"<a:pPr marL=\"342900\" indent=\"-342900\"><a:buAutoNum type=\"{kind}\"/></a:pPr>";
            var made = Slide(what, Box(50, 50, 400, 100, string.Concat(new[] { "one", "two" }.Select(t => $"<a:p>{looks}<a:r><a:rPr lang=\"en-US\" sz=\"1800\"/><a:t>{t}</a:t></a:r></a:p>"))));
            Says(what, made.Said("text:list-level-style-number", "style:num-format", "style:num-suffix"));
        }
    }

    /// <summary>Text that has shrunk, that may but has not yet, and distances that are shares of the letters' size.</summary>
    void TextsOfSlides()
    {
        const string shares = "<a:spcBef><a:spcPct val=\"50000\"/></a:spcBef><a:spcAft><a:spcPct val=\"20000\"/></a:spcAft>";
        var lines = string.Concat(Enumerable.Range(1, 6).Select(i => Said("a" + i, shares)));
        foreach (var (what, high, fits) in new[] { ("text that has shrunk", 90, "<a:normAutofit fontScale=\"62500\" lnSpcReduction=\"20000\"/>"), ("text that may shrink but has not", 90, "<a:normAutofit/>"), ("text that may shrink and need not", 290, "<a:normAutofit/>") })
        {
            var made = Slide(what, Box(50, 50, 300, high, lines, $"<a:bodyPr wrap=\"square\">{fits}</a:bodyPr>"));
            Says(what, made.Looks("a1", "draw:frame", "style:graphic-properties", "style:shrink-to-fit"), made.Around("a1", "draw:frame", "a:normAutofit", "a:lnSpcReduction"),
                made.Looks("a1", "text:p", "style:paragraph-properties", "a:spcBef", "a:spcAft", "fo:margin-top", "fo:margin-bottom"));
        }
    }
}
