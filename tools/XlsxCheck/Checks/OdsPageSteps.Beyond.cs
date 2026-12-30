using System.Globalization;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

public sealed partial class OdsPageSteps
{
    /// <summary>What reaches beyond its cell: lines of several, the edges of drawings, lowered letters.</summary>
    void Beyond()
    {
        const string two = "aa\nalpha beta gamma delta epsilon";
        static string Empty(int count) => $"<t:table-cell t:number-columns-repeated=\"{count}\"/>";
        var sides = Look("l", "f:wrap-option=\"no-wrap\"") + Look("m", "f:wrap-option=\"no-wrap\"", "f:text-align=\"center\"") + Look("r", "f:wrap-option=\"no-wrap\"", "f:text-align=\"end\"") + Column("c", "2cm") + Height("h", "1cm");
        var columns = Default(16, "c");

        // The lines of a text that does not wrap run on over empty cells beside it, and end before one that holds something.
        Prints("Lines run on over empty cells", Flat(Table(Row("h", Empty(4), Text(two, "l")) + Row("h", Empty(4), Text(two, "l"), Text("X")) + Row("h", Empty(4), Text(two, "m")) + Row("h", Empty(4), Text(two, "r")), columns), sides),
            "aa@284.4 70.7;alpha beta gamma delta epsilon@284.4 81.8;aa@284.4 99.0;alpha beta gamma delta epsilon@284.4 110.2;X@341.0 110.2;aa@306.1 127.4;alpha beta gamma delta epsilon@240.8 138.6;aa@328.0 155.8;alpha beta gamma delta epsilon@197.4 166.9");
        static IEnumerable<ClipItem> Cuts(IEnumerable<SceneItem> items) => items.SelectMany(item => item is ClipItem cut ? [cut] : item is IHoldsItems held ? Cuts(held.Items) : []);
        static string Shown(ClipItem cut) => string.Create(CultureInfo.InvariantCulture, $"{cut.X:0} to {cut.X + cut.Width:0}");
        using (var book = Opened(Flat(Table(string.Concat(new[] { "l", "m", "r" }.SelectMany(side => new[] { Row("h", Empty(4), Text(two, side)), Row("h", Empty(3), Text("X"), Text(two, side)), Row("h", Empty(4), Text(two, side), Text("X")) })), columns), sides)))
            Is("How far they show", "283 to 453, 283 to 453, 283 to 340, 227 to 397, 283 to 397, 227 to 340, 170 to 340, 283 to 340, 170 to 340",
                string.Join(", ", Cuts(book.Pages()[0].Items).Where(c => Texts(c.Items).Any(t => t.Text.Contains("aa", StringComparison.Ordinal))).Select(Shown)));

        // They take as many pages as one line does; a text in the middle of its cell runs on by half of what is too much.
        string Sheets(params string[] cells) => string.Concat(cells.Select((cell, i) => Table(Row(null, Empty(6), cell), columns, "S" + i)));
        using (var book = Opened(Flat(Sheets(Text("alpha beta gamma delta", "l"), Text("a\nalpha beta gamma delta", "l"), Text("alpha beta gamma delta epsilon", "l"), Text("alpha beta gamma delta epsilon\na", "l"),
            Text("alpha beta gamma delta epsilon zeta", "m"), Text("a\nalpha beta gamma delta epsilon zeta eta theta", "m"), Text("a\nalpha beta gamma delta epsilon zeta eta theta", "r")), sides)))
            Is("Pages of lines that run on", "1 1 2 2 1 2 1", Taken(book));

        // An object takes the cells behind a line from the hundredth of a millimeter on that is nearest to it, its own line half as far beyond it as it is wide.
        const string looks = "<s:style s:name=\"g0\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"none\" d:fill=\"none\"/></s:style><s:style s:name=\"g1\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"solid\" v:stroke-width=\"0cm\" d:fill=\"none\"/></s:style>"
            + "<s:style s:name=\"g2\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"solid\" v:stroke-width=\"0.1cm\" d:fill=\"none\"/></s:style><s:style s:name=\"g3\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"none\" d:fill=\"solid\" d:shadow=\"visible\" d:shadow-offset-x=\"0.3cm\" d:shadow-offset-y=\"0.3cm\"/></s:style>"
            + "<s:style s:name=\"b\" s:family=\"table-column\"><s:table-column-properties s:column-width=\"2cm\" f:break-before=\"page\"/></s:style>";
        string Ending(params (string Look, double End)[] objects) => string.Concat(objects.Select((o, i) => $"<t:table t:name=\"S{i}\" t:style-name=\"ta\"><t:shapes>"
            + string.Create(CultureInfo.InvariantCulture, $"<d:rect d:style-name=\"{o.Look}\" v:x=\"0.3cm\" v:y=\"0.2cm\" v:width=\"{o.End - 0.3:0.000}cm\" v:height=\"0.4cm\"/>") + $"</t:shapes>{Default(3, "c")}{Default(1, "b")}{Default(8, "c")}{Row(null, Empty(1))}</t:table>"));
        // Three columns of two centimeters are 6.0008 of them: 1134 twentieths of a point each.
        using (var book = Opened(Flat(Ending(("g0", 6), ("g0", 6.001), ("g1", 5.999), ("g1", 6), ("g2", 5.95), ("g2", 5.951), ("g3", 5.7), ("g3", 5.701)), looks + Column("c", "2cm"))))
            Is("Where objects reach the cells behind a line", "1 2 1 2 1 2 1 2", Taken(book));

        // What reaches over the cells of a page ends with them.
        using (var book = Opened(Flat($"<t:table t:name=\"S\" t:style-name=\"ta\"><t:shapes><d:rect d:style-name=\"g2\" v:x=\"14cm\" v:y=\"2cm\" v:width=\"5cm\" v:height=\"1cm\"/></t:shapes>{columns}{Row(null, Text("a"))}</t:table>", looks + Column("c", "2cm"))))
            Is("Objects end with the page's cells", "57 to 510|57 to 170", string.Join('|', book.Pages().Select(p => string.Join(' ', Cuts(p.Items).Where(c => c.Width > 100).Select(Shown).Distinct()))));

        // Rows that follow what they hold have room for lowered letters: a third of the size deeper, 58 percent as large.
        const string lowered = "<s:style s:name=\"low\" s:family=\"text\"><s:text-properties s:text-position=\"-33% 58%\"/></s:style><s:style s:name=\"high\" s:family=\"text\"><s:text-properties s:text-position=\"33% 58%\"/></s:style>";
        static string Spanned(string style) => $"<t:table-cell o:value-type=\"string\"><x:p>x<x:span x:style-name=\"{style}\">2</x:span></x:p></t:table-cell>";
        Prints("Rows of lowered letters", Flat(Table(Row("f", Text("A"), Spanned("high")) + Row("f", Text("B"), Spanned("low")) + Row("f", Text("C")), columns), lowered + Column("c", "2cm") + Height("f", "1.4cm", fitted: true)), "2@119.3 63.1;A@57.6 66.4;x@114.2 66.4;x@114.2 79.0;B@57.6 81.2;2@119.3 82.2;C@57.6 94.0");

        // Headers and footers show where the page's style says something of their room, two centimeters from the cells unless it says how far.
        const string words = "<s:header><x:p>head</x:p></s:header><s:footer><x:p>foot</x:p></s:footer>", room = "<s:header-footer-properties f:min-height=\"1cm\" f:margin-bottom=\"0.3cm\"/>", height = "<s:header-footer-properties f:min-height=\"1cm\"/>",
            fixedly = "<s:header-footer-properties v:height=\"1cm\" f:margin-bottom=\"1cm\"/>";
        foreach (var (what, bands, wanted) in new[] { ("nothing", "", "a@57.6 66.4"), ("nothing of their room", "<s:header-style/><s:footer-style><s:header-footer-properties/></s:footer-style>", "a@57.6 66.4"), ("the header's room", $"<s:header-style>{room}</s:header-style>", "head@286.6 70.0;a@57.6 94.7"),
            ("its height alone", $"<s:header-style>{height}</s:header-style>", "head@286.5 65.8;a@57.7 134.2"), ("a height that leaves none", $"<s:header-style>{fixedly}</s:header-style>", "a@57.6 94.7") })
            Prints("Headers where the page's style says " + what, Flat(Table(Row(null, Text("a"))), master: words, bands: bands), wanted);

        // One without words is as high as a line at least.
        foreach (var (low, wanted) in new[] { ("0cm", "a@57.6 77.5"), ("0.3cm", "a@57.6 77.5"), ("0.5cm", "a@57.6 80.5") })
            Prints($"An empty header {low} high", Flat(Table(Row(null, Text("a"))), master: "<s:header/><s:footer s:display=\"false\"/>", bands: $"<s:header-style><s:header-footer-properties f:min-height=\"{low}\" f:margin-bottom=\"0cm\"/></s:header-style>"), wanted);
    }
}
