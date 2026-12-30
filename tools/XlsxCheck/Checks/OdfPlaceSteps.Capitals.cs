using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>Letters over several lines a paragraph begins with (style:drop-cap) in <see cref="OdfPlaceSteps"/>: how large they are, where they and the lines beside them stand.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>Letters over lines, as a paragraph's style says them.</summary>
    static string Over(int lines, string more = "") => $"<style:drop-cap style:lines=\"{lines}\" {more}/>";

    /// <summary>A word that fills a line beside large letters, ending with a number.</summary>
    static string Long(int number) => new string('w', 40) + number;

    /// <summary>A text whose paragraph "Big" begins with letters over lines: <paramref name="opening"/> and the rest of the first word, then five words of a line each.</summary>
    static string Opened(string over, string opening = "A", string looks = "", string letters = "", string automatic = "", string settings = "", string styles = "", int words = 5) =>
        Text(P("before") + P(opening + "bb " + string.Join(' ', Enumerable.Range(1, words).Select(Long)), "Big") + P("after"), Para("Big", looks, letters, within: over) + automatic, styles, settings: settings);

    /// <summary>The words asked for in such a text: the large letter, the rest of its word, the lines after the first, the next paragraph.</summary>
    static string Beside(string letter, params int[] lines) => letter + ", bb, " + string.Concat(lines.Select(l => Long(l) + ", ")) + "after";

    void Capitals()
    {
        // How large they are goes by the outlines of their font, which here the engine and LibreOffice take from the computer.
        void Large(string what, string words, string file) => Stand(what, words, file.Replace("Liberation Serif", "Times New Roman"));

        foreach (var lines in new[] { 2, 3, 5 })
            Large($"a letter over {lines} lines", Beside("A", 2, 3, 4, 5), Opened(Over(lines)));
        Large("a letter over a single line", "Abb, " + Long(2) + ", after", Opened(Over(1)));
        Large("a letter over lines at a distance", Beside("A", 2, 3, 4), Opened(Over(3, "style:distance=\"0.6cm\"")));
        Large("letters over lines", Beside("x", 2, 3, 4), Opened(Over(3, "style:length=\"3\""), "x y"));
        Large("a word over lines", Beside("p", 2, 3, 4), Opened(Over(3, "style:length=\"word\""), "p "));
        Large("letters over lines set apart", "xy, bb, " + Long(2) + ", " + Long(4) + ", after", Opened(Over(3, "style:length=\"2\""), S("xy", "Wide"), automatic: Span("Wide", "fo:letter-spacing=\"3pt\"")));
        Large("a letter over lines, in the look of a common style", Beside("A*", 2, 3), Opened(Over(3, "style:style-name=\"Red\""), styles: Span("Red", "fo:color=\"#ff0000\" fo:font-size=\"20pt\"")));
        Large("a letter over lines with a look of its own", Beside("A*", 2, 3), Opened(Over(3), S("A", "Blue"), automatic: Span("Blue", "fo:color=\"#0000ff\" fo:font-weight=\"bold\" fo:font-size=\"20pt\"")));
        foreach (var align in new[] { "center", "end" })
        {
            Large("a letter over lines, " + align, Beside("A", 1, 2, 3, 4), Opened(Over(3), looks: $"fo:text-align=\"{align}\""));
            Large($"a letter over lines, {align}, a word on the first", Beside("A", 2, 3), Opened(Over(3), looks: $"fo:text-align=\"{align}\"").Replace(Long(1), Long(1) + "wwwwww"));
        }

        Large("a letter over lines of an indented paragraph", Beside("A", 2, 3, 4), Opened(Over(3), looks: "fo:margin-left=\"1.5cm\" fo:text-indent=\"-1cm\""));
        foreach (var height in new[] { "150%", "80%", "20pt" })
            Large("a letter over lines of " + height, Beside("A", 2, 3, 4), Opened(Over(3), looks: $"fo:line-height=\"{height}\""));
        Large("a letter over lines of larger letters", Beside("A", 2, 3, 4), Opened(Over(3), automatic: Span("More", "fo:font-size=\"20pt\"")).Replace(" " + Long(2), " " + S("xx", "More") + " " + Long(2)));

        // What reaches below the line: the letters stand on it, or on their feet, as the text wants it.
        foreach (var settings in new[] { "DropCapPunctuation=true", "DropCapPunctuation=false", "" })
            Large("a letter with a foot over lines, " + settings, Beside("g", 2, 3), Opened(Over(3), "g", settings: settings));
        Large("a letter with a foot over lines, no settings", Beside("g", 2, 3), Text(P("before") + P("gbb " + string.Join(' ', Enumerable.Range(1, 4).Select(Long)), "Big") + P("after"), Para("Big", within: Over(3)), settings: null));
        Large("a word with a foot over lines", Beside("g", 2, 3), Opened(Over(3, "style:length=\"word\""), "g ", settings: "DropCapPunctuation=true"));

        // No more lines than the paragraph has, and no large letters where that is one.
        foreach (var words in new[] { 1, 2 })
            Large($"a letter over lines of a paragraph of {words}", words == 1 ? Long(1) + ", after" : Beside("A", 1, 2), Opened(Over(4), words: words));
        Large("a letter over lines whose first is broken", Beside("A", 2, 3), Opened(Over(3)).Replace("bb " + Long(1), "bb" + Break + Long(1)));
        Large("a letter over lines behind a field", "1, Abb, " + Long(2) + ", after", Opened(Over(3), "<text:page-number text:select-page=\"current\">1</text:page-number> A"));

        // Where nothing has room beside them they are letters like the others.
        static string Narrow(string width, string more = "") => Text(P("before") + P(TextBox("Slim", $"text:anchor-type=\"paragraph\" svg:width=\"{width}\" svg:height=\"{(more.Length > 0 ? "3cm" : "7cm")}\"", P("Aq rs tu vx yz op", "Big")) + "beside") + P("after"),
            Para("Big", within: Over(3)) + Shape("Slim", $"fo:margin=\"0cm\" {Bare} style:wrap=\"none\" style:vertical-pos=\"top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"left\" style:horizontal-rel=\"paragraph\" {more}", "Frame"));
        Large("a letter over lines in a frame", "A, q, tu, op, beside", Narrow("2cm"));
        Large("a letter over lines in a frame too narrow for it", "rs, beside", Narrow("1.3cm"));
        Large("a letter over lines of turned text", "A, q, op, beside", Narrow("4cm", "style:writing-mode=\"tb-rl\""));

        // In cells, lists, boxes, and beside a frame.
        Large("a letter over lines in a cell", Beside("A", 2, 3, 4), Regex.Replace(Opened(Over(3)), "<text:p text:style-name=\"Big\">.*?</text:p>",
            m => "<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell>" + m.Value + "</table:table-cell></table:table-row></table:table>"));
        foreach (var mode in new[] { "label-alignment", "label-width-and-position" })
        {
            Large("a letter over lines in a list, " + mode, "1., " + Beside("A", 2, 3, 4), Regex.Replace(Opened(Over(3), automatic: ListStyle("L", Level(1, $"text:list-level-position-and-space-mode=\"{mode}\""
                + (mode == "label-alignment" ? "" : " text:space-before=\"0.5cm\" text:min-label-width=\"0.7cm\""), mode == "label-alignment" ? Aligned("1.2cm", "-0.7cm") : ""))), "<text:p text:style-name=\"Big\">.*?</text:p>", m => Items("L", m.Value)));
        }

        Large("a letter over lines in a box", Beside("A", 2, 3, 4), Opened(Over(3), looks: Lined));
        Large("a letter over lines beside a frame", "ff, " + Beside("A", 2, 3, 4), Regex.Replace(Opened(Over(3), automatic: Shape("Left",
            $"fo:margin=\"0cm\" fo:margin-right=\"0.3cm\" {Bare} style:wrap=\"parallel\" style:vertical-pos=\"top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"left\" style:horizontal-rel=\"paragraph\"", "Frame")),
            "(<text:p text:style-name=\"Big\">)", m => m.Value + TextBox("Left", "text:anchor-type=\"paragraph\" svg:width=\"1cm\" svg:height=\"0.9cm\"", P("ff"))));

        // The lines beside them stay together at the end of a page, and so does what is kept with them.
        foreach (var above in new[] { 12, 13, 14, 15 })
        {
            Large($"a letter over lines below {above} others", above == 12 ? $"x11, A, bb, {Long(2)}, {Long(3)}" : above == 13 ? $"x12, A, bb, {Long(3)}, 2:{Long(4)}, 2:zz" : $"x{above - 1}, 2:A, 2:bb, 2:{Long(3)}, 2:zz",
                OnLowPages(Many('x', above) + P("Abb " + string.Join(' ', Enumerable.Range(1, 4).Select(Long)), "Big") + P("zz"), automatic: Para("Big", within: Over(3))));
        }

        Large("a heading kept with a paragraph that begins with a letter over lines", $"x12, 2:hh, 2:A, 2:bb, 2:{Long(2)}, 2:zz",
            OnLowPages(Many('x', 13) + P("hh", "Kept") + P("Abb " + string.Join(' ', Enumerable.Range(1, 4).Select(Long)), "Big") + P("zz"), automatic: Para("Big", within: Over(3))));
        EditedCapitals();
    }

    /// <summary>Large letters are a paragraph of their own to who edits the text: found where they stand, changed, taken away and made, and saved as they were.</summary>
    void EditedCapitals()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        var path = Path.Combine(at, "capital.fodt");
        System.IO.File.WriteAllText(path, Opened(Over(3)).Replace("Liberation Serif", "Times New Roman"), new UTF8Encoding(false));
        using var document = WordDocument.Open(path);
        var letter = document.After(document.Beginning!.Value)!.Value;
        var rest = document.After(letter)!.Value;
        static string Shown(PlacesItem? item) => item == null ? "none" : FormattableString.Invariant($"{string.Join(' ', item.Offsets)}: {item.Starts[0]:0} to {item.Ends[^1]:0}, {item.Top:0} to {item.Bottom:0}");
        string Places(int paragraph) => Shown(document.Scene(0).Items.SelectMany(All).OfType<PlacesItem>().FirstOrDefault(p => p.Block == paragraph));
        static IEnumerable<SceneItem> All(SceneItem item) => item is IHoldsItems holder ? holder.Items.SelectMany(All) : [item];
        string Laid(WordDocument one) => string.Join(' ', Pieces([one.Scene(0)], 1).Select(p => FormattableString.Invariant($"{p.Text}@{p.At(0).X:0.0}/{p.At(0).Y:0.0}")));
        string Again(out string styles)
        {
            var saved = Path.Combine(at, "capital-again.fodt");
            document.Save(saved);
            var file = System.IO.File.ReadAllText(saved);
            var own = Regex.Matches(file, "<text:p text:style-name=\"([^\"]*)\"")[1].Groups[1].Value;
            styles = Regex.Match(file, $"<style:style style:name=\"{own}\"[^>]*[^/]>(?:(?!</style:style>).)*?<style:drop-cap ([^>]*)/>", RegexOptions.Singleline) is { Success: true } said ? string.Join(' ', Regex.Matches(said.Groups[1].Value, " ?style:([a-z]+=\"[^\"]*\")").Select(m => m.Groups[1].Value)) : "none";
            using var opened = WordDocument.Open(saved);
            return Laid(opened) == Laid(document) ? "as shown" : "shown " + Laid(document) + " but opened again " + Laid(opened);
        }

        Is("the place of a letter over lines", "3 lines, page 0, 0 1: 57 to 98, 71 to 112", FormattableString.Invariant($"{document.DropCapOf(letter)?.Lines} lines, page {document.PageOf(letter, 0)}, {Places(letter)}"));
        document.Insert(letter, 1, "B");
        Is("a letter more over lines", "as shown, lines=\"3\" length=\"2\" distance=\"0pt\"", $"{Again(out var styles)}, {styles}");
        document.Insert(rest, 0, "cc ");
        Is("words put in beside letters over lines", "as shown, lines=\"3\" length=\"2\" distance=\"0pt\"", $"{Again(out styles)}, {styles}");
        document.Remove(letter);
        Is("letters over lines taken away", "as shown, none", $"{Again(out styles)}, {styles}");
        document.DropCap(rest, 4);
        Is("a letter set over lines", "as shown, lines=\"4\" length=\"1\" distance=\"0pt\"", $"{Again(out styles)}, {styles}");
        for (var k = 0; k < 4; k++)
            document.Undo();
        Is("letters over lines after all was undone", "the file itself", Unchanged() ? "the file itself" : "another");

        bool Unchanged()
        {
            var saved = Path.Combine(at, "capital-again.fodt");
            document.Save(saved);
            return System.IO.File.ReadAllBytes(saved).AsSpan().SequenceEqual(System.IO.File.ReadAllBytes(path));
        }
    }
}
