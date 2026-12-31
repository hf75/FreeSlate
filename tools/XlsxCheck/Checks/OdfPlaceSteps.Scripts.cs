namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>Rubies stand over, under or beside letters that are letters of the line like all others, and break with these.</summary>
    void Rubies()
    {
        static string Ruby(string look, string letters, string over) => $"<text:ruby text:style-name=\"{look}\"><text:ruby-base>{letters}</text:ruby-base><text:ruby-text>{over}</text:ruby-text></text:ruby>";
        static string Look(string name, string looks) => $"<style:style style:name=\"{name}\" style:family=\"ruby\"><style:ruby-properties {looks}/></style:style>";
        const string small = "fo:font-family=\"'Liberation Sans'\" fo:font-size=\"12pt\" style:font-family-asian=\"'MS Gothic'\" style:font-size-asian=\"12pt\" style:font-family-complex=\"Tahoma\" style:font-size-complex=\"12pt\"";
        (string Name, string Letters, string Over)[] kinds = [("a wide one", "ab", "alongerone"), ("a narrow one", "aaaa bbbb cccc", "over"), ("letters of Asia", "\u6F22\u5B57\u540D", "\u304B\u3093")];
        string[] sides = ["left", "center", "right", "distribute-letter", "distribute-space"];
        foreach (var (where, position) in new[] { ("over", "style:ruby-position=\"above\""), ("under", "style:ruby-position=\"below\""), ("somewhere", "") })
        {
            foreach (var (name, letters, over) in kinds)
            {
                // What is spread stands as letters of their own.
                var body = string.Concat(sides.Select((side, i) => P($"v{i}", "W") + P($"x{i} {Ruby("R" + i, letters, over)} y{i}", "W")));
                Stand($"rubies {where} their letters, {name}", string.Join(", ", sides.Select((_, i) => $"v{i}, x{i}, y{i}")) + ", zz", Text(body + P("zz"), Para("W", "", small) + string.Concat(sides.Select((side, i) => Look("R" + i, $"style:ruby-align=\"{side}\" {position}")))));
                foreach (var side in sides[..3])
                    Stand($"a ruby {where} its letters at the {side}, {name}", $"vv, xx, {letters.Split(' ')[0]}, {over}, zz", Text(P("vv", "W") + P($"xx {Ruby("R", letters, over)} zz", "W"), Para("W", "", small) + Look("R", $"style:ruby-align=\"{side}\" {position}")));
            }
        }
        Stand("a ruby beside its letters", "vv, xx, \u6F22\u5B57\u540D, \u304B, zz, nn", Text(P("vv", "W") + P($"xx {Ruby("R", "\u6F22\u5B57\u540D", "\u304B\u3093")} zz", "W") + P("nn", "W"), Para("W", "", small) + Look("R", "style:ruby-align=\"left\" loext:ruby-position=\"inter-character\"")));

        // The letters go to the next line together, and break where one line has too little room for them; the ruby stands over the first part.
        var plain = Look("R", "style:ruby-align=\"left\" style:ruby-position=\"above\"") + Para("W", "", small);
        Stand("a ruby that goes to the next line", "mm, aaaa, bbbb, over, nn", Text(P(Words("mm", 18) + " " + Ruby("R", "aaaa bbbb cccc dddd eeee", "over") + " nn", "W"), plain));
        Stand("a ruby over more than a line", "vv, aa, over, bb, zz", Text(P("vv", "W") + P(Ruby("R", "aa " + Words("mm", 30) + " bb", "over") + " zz", "W"), plain));
        Stand("a ruby of letters of Asia over more than a line", "vv, \u304B\u3093, zz", Text(P("vv", "W") + P(Ruby("R", string.Concat(Enumerable.Repeat("\u6F22\u5B57", 30)), "\u304B\u3093") + "zz", "W"), plain));
    }

    /// <summary>A fifth of the letters' size lies between those of Asia and others; what a field shows has it behind it.</summary>
    void RoomBetweenScripts()
    {
        const string both = "\u6F22 a \u5B57 1 \u540D \u00BD \u4EA4 \u05D0 \u4EEE \u0434 \u6587 ( b ) \u6F22 zz";
        var close = both.Replace(" ", "", StringComparison.Ordinal);
        foreach (var (what, looks) in new[] { ("", ""), (" that says none", "style:text-autospace=\"none\""), (" that is justified", "fo:text-align=\"justify\"") })
            Stand("room between letters of Asia and others in a paragraph" + what, "vv, " + string.Join(", ", both.Split(' ').SkipLast(1).Where(w => w is not ("\u6F22" or "(" or "b" or ")" or "\u00BD"))) + ", nn", Text(P("vv") + P(close, "W") + P("nn"), Para("W", looks, Scripts)));
        const string page = "<text:page-number text:select-page=\"current\">1</text:page-number>";
        Stand("room beside what a field shows", "vv, 1, aa, \u5B57, bb, \u540D, cc, nn", Text(P("vv") + P($"\u6F22{page}aa\u5B57{page}\u4EA4bb<text:s/>\u540D{page}<text:s/>cc", "W") + P("nn"), Para("W", "", Scripts)));
        Stand("room at the edges of rubies", "vv, aa, cc, bb, dd, ee, \u6587, ff, nn", Text(P("vv") + P($"aa{Over("\u5B57")}cc \u6F22{Over("bb")}\u540D", "W") + P($"\u6F22{Over("\u5B57dd")}\u540D ee{Over("\u6587")}<text:s/>ff", "W") + P("nn"), Para("W", "", Scripts)
            + "<style:style style:name=\"R\" style:family=\"ruby\"><style:ruby-properties style:ruby-align=\"left\" style:ruby-position=\"below\"/></style:style>"));
        Stand("blanks and signs behind tabs, breaks and fields", "vv, aa, bb, cc, dd, ee, ff, nn", Text(P("vv") + P($"\u6F22{Tab} aa", "W") + P($"\u6F22{Break}<text:s/>bb", "W") + P($"\u6F22{page} cc", "W") + P($"\u6F22{Tab}( dd", "W") + P($"\u6F22{page}( ee", "W")
            + P($"\u6F22 ff", "W") + P("nn"), Para("W", "", Scripts)));
    }

    static string Over(string letters) => $"<text:ruby text:style-name=\"R\"><text:ruby-base>{letters}</text:ruby-base><text:ruby-text>\u304B</text:ruby-text></text:ruby>";

    /// <summary>Between letters of both directions a field stands for one sign, a break begins anew.</summary>
    void FieldsAmongDirections()
    {
        const string page = "<text:page-number text:select-page=\"current\">1</text:page-number>", pages = "<text:page-count>1</text:page-count>";
        (string What, string Words, string Text)[] cases =
        [
            ("behind letters from right to left", "\u05D0", $"\u05D0 {page}"), ("between letters from right to left", "\u05D0, \u05D1, 1", $"\u05D0 {page} \u05D1"), ("among all letters", "\u05D0, \u05D1, \u05D2, a", $"\u05D0 {page} a \u05D1 {pages} \u05D2"),
            ("alone", "1", page), ("between signs", "1, -, +", $"- {page} +"), ("before letters from right to left", "1, \u05D0", $"{page} . \u05D0"), ("between letters from left to right", "a, 1, b", $"a {page} b"),
            ("beside digits", "\u05D0, 23, 45", $"\u05D0 23 {page} 45"),
        ];
        foreach (var (way, mode) in new[] { ("", "lr-tb"), (" from right to left", "rl-tb") })
        {
            foreach (var (what, words, text) in cases)
                Stand($"a field {what} in a paragraph{way}", words + ", zz", Text(P(text, "W") + P("zz"), Para("W", $"style:writing-mode=\"{mode}\"", Scripts)));
            Stand("lines of both directions in a paragraph" + way, "\u05D0, 11, b, 22, \u05D1, \u05D2, zz", Text(P($"\u05D0{Break}11 b{Break}22 \u05D1{Break}(33) \u05D2", "W") + P("zz"), Para("W", $"style:writing-mode=\"{mode}\"", Scripts)));
        }
    }

    /// <summary>Letters of several sizes and rubies in a line align as their paragraph says, on vertical pages their middles where it says nothing.</summary>
    void LettersAlignedInLines()
    {
        static string Size(int points) => Span("s" + points, $"fo:font-size=\"{points}pt\"");
        static string Ruby(string side, string letters, string ruby) =>
            $"<text:ruby text:style-name=\"{side}\"><text:ruby-base>{letters}</text:ruby-base><text:ruby-text text:style-name=\"s6\">{ruby}</text:ruby-text></text:ruby>";
        var body = P("aa " + S("bb", "s24") + " " + S("cc", "s8")) + P($"dd {Ruby("above", "ee", "up")} ff") + P($"gg {Ruby("below", S("hh", "s8"), "down")} {S("ii", "s24")}")
            + P($"jj {S("kk", "lift")} ll") + P("nn");
        var looks = Size(8) + Size(24) + Span("lift", "style:text-position=\"33% 58%\"")
            + string.Concat(new[] { "above", "below" }.Select(side => $"<style:style style:name=\"{side}\" style:family=\"ruby\"><style:ruby-properties style:ruby-align=\"left\" style:ruby-position=\"{side}\"/></style:style>"))
            + "<style:page-layout style:name=\"down\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\" fo:margin=\"2cm\" style:writing-mode=\"tb-rl\"/></style:page-layout>";
        foreach (var align in new[] { "", "auto", "baseline", "top", "middle", "bottom" })
        {
            var standard = $"<style:style style:name=\"Standard\" style:family=\"paragraph\"><style:paragraph-properties{(align.Length > 0 ? $" style:vertical-align=\"{align}\"" : "")}/></style:style>";
            var said = align.Length > 0 ? "aligned " + align : "of a paragraph that says no alignment";
            Stand("letters of several sizes " + said, "aa, bb, cc, dd, ee, ff, gg, hh, ii, jj, ll, nn", Text(body, looks, Size(6), standard: standard));
            Stand($"letters of several sizes {said} on a vertical page", "aa, bb, cc, dd, ee, ff, gg, hh, ii, jj, ll, nn", Text(body, looks, Size(6), standard: standard, masters: Masters(Master("Standard", "down"))));
        }
    }

    /// <summary>A table that says nothing of its direction runs as the common paragraph style "Standard" says, one that says "page" as what it stands in.</summary>
    void DirectionsOfTables()
    {
        string[] modes = ["", "page", "lr-tb", "rl-tb"];
        static string Mode(string mode) => mode.Length > 0 ? $"style:writing-mode=\"{mode}\"" : "";
        const string columns = "<style:style style:name=\"a\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"4cm\"/></style:style><style:style style:name=\"b\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"6cm\"/></style:style>"
            + "<style:style style:name=\"c\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"none\"/></style:style>";
        var looks = columns + Para("L", "style:writing-mode=\"lr-tb\"", parent: null) + string.Concat(modes.Select((mode, m) => $"<style:style style:name=\"t{m}\" style:family=\"table\"><style:table-properties style:width=\"10cm\" table:align=\"left\" {Mode(mode)}/></style:style>"));
        var body = string.Concat(modes.Select((_, m) => $"<table:table table:name=\"t{m}\" table:style-name=\"t{m}\"><table:table-column table:style-name=\"a\"/><table:table-column table:style-name=\"b\"/><table:table-row><table:table-cell table:style-name=\"c\">"
            + $"{P("aa" + m, "L")}</table:table-cell><table:table-cell table:style-name=\"c\">{P("bb" + m, "L")}</table:table-cell></table:table-row></table:table>{P("zz", "L")}"));
        foreach (var (what, standard, usual) in new[]
        {
            ("the common style from right to left", "rl-tb", ""), ("the common style from left to right", "lr-tb", "rl-tb"), ("a common style like the page", "page", ""), ("the default style from right to left", "", "rl-tb"), ("no common style", null, "rl-tb"),
        })
        {
            Stand("tables of a text with " + what, string.Join(", ", modes.Select((_, m) => $"aa{m}, bb{m}")), Text(body, looks, usual: Mode(usual),
                standard: standard == null ? "" : $"<style:style style:name=\"Standard\" style:family=\"paragraph\"><style:paragraph-properties {Mode(standard)}/></style:style>"));
        }
    }

    /// <summary>An object that belongs to a paragraph knows no letter it stands at: a place that counts from one counts from the paragraph.</summary>
    void PlacesByALetter()
    {
        string[] sides = ["left", "center", "right", "from-left"];
        foreach (var anchor in new[] { "paragraph", "char" })
        {
            Stand($"places by a letter of frames of a {anchor}", string.Join(", ", sides.Select((_, i) => $"ab{i}")) + ", zz", Text(string.Concat(sides.Select((side, i) => P("mm mm " + Custom("f" + i,
                    $"text:anchor-type=\"{anchor}\" svg:x=\"1cm\" svg:y=\"0.6cm\" svg:width=\"3cm\" svg:height=\"0.9cm\"", P("ab" + i)) + "mm mm", "W"))) + P("zz"),
                Para("W", "fo:margin-left=\"3cm\" fo:margin-bottom=\"2cm\"") + string.Concat(sides.Select((side, i) => Shape("f" + i, $"{Bare} draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\" "
                    + $"style:wrap=\"run-through\" style:horizontal-pos=\"{side}\" style:horizontal-rel=\"char\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"")))));
        }
    }
}
