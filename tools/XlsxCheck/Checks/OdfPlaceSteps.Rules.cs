using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>
    /// The lines under, through and above letters: from where to where they reach, how high their middle lies on the page and how thick they are, in points, as
    /// LibreOffice prints them (but for the end of the tab behind a label, where it leaves a gap). In Times New Roman, whose own words for them count.
    /// </summary>
    void LinesOfLetters()
    {
        static string Line(string place, string kind = "solid", string more = "") =>
            $"style:text-{place}-style=\"{kind}\" style:text-{place}-width=\"auto\" style:text-{place}-color=\"font-color\" {(more.Length > 0 ? $"style:text-{place}-{more} " : "")}";
        static string Letters(int size) => $"fo:font-family=\"Times New Roman\" fo:font-size=\"{size}pt\" ";
        var all = Line("underline") + Line("line-through") + Line("overline");
        var spans = Span("All", Letters(40) + all) + Span("Both", Letters(40) + Line("underline") + Line("line-through")) + Span("Small", Letters(12) + Line("underline")) + Span("Large", Letters(24) + Line("underline")) + Span("Up", Letters(24) + Line("underline") + "style:text-position=\"super 58%\"")
            + Span("Double", Letters(40) + Line("underline", more: "type=\"double\"")) + Span("Words", Letters(24) + Line("overline", more: "mode=\"skip-white-space\"")) + Span("Dashed", Letters(40) + Line("overline", "dash"));
        var list = "<text:list-style style:name=\"L\"><text:list-level-style-number text:level=\"1\" style:num-format=\"1\" style:num-suffix=\".\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\">"
            + "<style:list-level-label-alignment text:label-followed-by=\"listtab\" text:list-tab-stop-position=\"1.5cm\" fo:text-indent=\"-1cm\" fo:margin-left=\"1.5cm\"/></style:list-level-properties></text:list-level-style-number></text:list-style>";
        var item = $"<text:list text:style-name=\"L\"><text:list-item>{P("item", "Lined")}</text:list-item></text:list>";
        var body = P(S("under", "All")) + P(S("small", "Small") + S("LARGE", "Large") + S("small", "Small")) + P(S("text", "Large") + S("up", "Up") + S("text", "Large")) + P(S("two", "Double")) + P(S("one two", "Words")) + item;
        var automatic = spans + list + Para("Lined", "", Letters(24) + all);
        Compare("a text", "lines.fodt", Text(body, automatic, settings: null), "56.8-147.8 60.7 2.00, 56.8-147.8 84.8 2.00, 56.8-147.8 99.5 2.00, 56.7-188.5 127.8 1.00, 56.7-142.5 156.0 1.20, 56.8-116.8 199.4 1.40, 56.8-116.8 203.6 1.40, "
            + "56.8-91.4 206.2 1.20, 97.4-133.4 206.2 1.20, 99.3-141.9 233.8 1.20, 70.9-141.9 248.3 1.20, 99.2-141.8 257.2 1.20");
        Compare("a text with dashes", "lines-dash.fodt", Text(P(S("d", "Dashed")), automatic), "56.8-64.8 60.7 2.00, 68.8-76.8 60.7 2.00");
        // A label has the lines under and above its paragraph's letters only in files whose settings are older than one of them.
        var older = Text(item, automatic, settings: "");
        Compare("a text with old settings", "lines-set.fodt", older[..older.IndexOf("<config:config-item config:name=\"Consider", StringComparison.Ordinal)] + older[older.IndexOf("<config:config-item config:name=\"Continuous", StringComparison.Ordinal)..], "70.9-141.9 59.0 1.20, 70.9-141.9 73.5 1.20, 70.8-141.8 82.4 1.20");

        var frame = Shape("s", "fo:padding=\"0cm\" draw:auto-grow-height=\"false\"", "standard");
        string At(int y, string text) => TextBox("s", $"svg:x=\"2cm\" svg:y=\"{y}cm\" svg:width=\"20cm\" svg:height=\"2cm\"", text);
        var slide = At(1, P(S("under", "Both"), "Q")) + At(4, P(S("small", "Small") + S("LARGE", "Large"), "Q")) + At(7, P(S("text", "Large") + S("up", "Up"), "Q")) + At(10, P(S("two", "Double"), "Q"));
        Compare("a slide", "lines.fodp", Drawing(slide, spans + frame + Para("Q"), kind: "presentation"), "56.7-147.6 54.7 2.01, 56.7-147.6 69.4 2.01, 56.7-82.6 136.5 0.60, 82.7-162.6 138.0 1.19, 92.7-106.6 213.8 0.71, 56.7-92.6 223.1 1.19, 56.7-116.6 323.2 1.39, 56.7-116.6 327.4 1.39");

        // Lines above letters stay in documents of Word and in texts written from them.
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is not { Length: > 0 })
        {
            var (office, again) = (Path.Combine(at, "lines.docx"), Path.Combine(at, "lines-again.fodt"));
            using (var text = WordDocument.Open(Path.Combine(at, "lines.fodt")))
                text.Save(office);
            using (var text = WordDocument.Open(office))
                text.Save(again);
            static string Above(string path) => string.Join(", ", Lines(DocxConverter.ToScenes(path)[0].Items, Matrix.Identity).Where(l => l.From < 60).OrderBy(l => l.Middle).Take(1).Select(l => FormattableString.Invariant($"{l.From:0.0}-{l.To:0.0} {l.Middle:0.0} {l.Thick:0.00}")));
            Is("a line above letters written from a document of Word", Above(office), Above(again));
            Is("the words of its style", "solid single auto continuous font-color", string.Join(' ', Regex.Matches(System.IO.File.ReadAllText(again), "text-overline-style=\"(\\w+)\"" + string.Concat(new[] { "type", "width", "mode", "color" }.Select(n => $" style:text-overline-{n}=\"([^\"]+)\"")))
                .Where(m => m.Groups[1].Value == "solid").Take(1).SelectMany(m => m.Groups.Values.Skip(1)).Select(g => g.Value)));
        }

        void Compare(string what, string name, string file, string measured)
        {
            var path = Path.Combine(at, name);
            System.IO.File.WriteAllText(path, file, new UTF8Encoding(false));
            if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
                return;
            var got = (name.EndsWith('t') ? Lines(DocxConverter.ToScenes(path)[0].Items, Matrix.Identity) : Lines(PptxConverter.ToScenes(path)[0].Items, Matrix.Scale(72.0 / 96, 72.0 / 96))).OrderBy(l => l.Middle).ThenBy(l => l.From).ToList();
            // Pieces of one line that follow each other are one, as in the print.
            for (var i = got.Count - 1; i > 0; i--)
            {
                if (Math.Abs(got[i].Middle - got[i - 1].Middle) < 0.05 && Math.Abs(got[i].From - got[i - 1].To) < 0.3 && Math.Abs(got[i].Thick - got[i - 1].Thick) < 0.02)
                {
                    got[i - 1] = got[i - 1] with { To = got[i].To };
                    got.RemoveAt(i);
                }
            }
            var said = measured.Split(", ").Select(line =>
            {
                var numbers = line.Split(' ', '-').Select(Number).ToArray();
                return got.Any(l => Math.Abs(l.From - numbers[0]) < 1 && Math.Abs(l.To - numbers[1]) < 1 && Math.Abs(l.Middle - numbers[2]) < 0.4 && Math.Abs(l.Thick - numbers[3]) < 0.15) ? line : "no " + line;
            }).ToList();
            Is($"lines of letters in {what}", measured, got.Count == said.Count && said.TrueForAll(s => !s.StartsWith("no ", StringComparison.Ordinal)) ? measured
                : string.Join(", ", got.Select(l => string.Create(CultureInfo.InvariantCulture, $"{l.From:0.0}-{l.To:0.0} {l.Middle:0.0} {l.Thick:0.00}"))));
        }

        static IEnumerable<(double From, double To, double Middle, double Thick)> Lines(IEnumerable<SceneItem> items, Matrix turned) => items.SelectMany(item => item switch
        {
            IHoldsItems holder => Lines(holder.Items, turned.Then(Turned(item))),
            RectItem bar when bar.Height < 10 => [Bar(bar.X, bar.Y, bar.Width, bar.Height, turned)],
            ShapeRectItem bar when bar.Height < 10 => [Bar(bar.X, bar.Y, bar.Width, bar.Height, turned)],
            _ => [],
        });

        static (double From, double To, double Middle, double Thick) Bar(double x, double y, double width, double height, Matrix turned)
        {
            var ((left, top), (right, bottom)) = (turned.Map((x, y)), turned.Map((x + width, y + height)));
            return (left, right, (top + bottom) / 2, bottom - top);
        }
    }
}
