using FreeSlate;

namespace XlsxCheck.Checks;

// Where the words of LibreOffice's sheets stand once a condition's style is laid over a cell, in the fonts that stand in for those nobody
// has, and in the notes that show. The places are those of LibreOffice's own prints.
public sealed partial class OdsPageSteps
{
    static string Full(string markup) => Short().Replace(markup, m => Prefixes[m.Value]);

    /// <summary>The same file with more among its common styles.</summary>
    static byte[] Shared(byte[] file, string styles) => Changed(file, ("</office:styles>", Full(styles) + "</office:styles>"));

    /// <summary>What a condition's style says is laid over what the cell itself says, each part by itself, with what the style "Default" says.</summary>
    void Conditioned()
    {
        var looks = new (string Cell, string Paragraph, string Text, string More)[]
        {
            ("", "", "", ""), ("", "", "f:font-size=\"20pt\"", ""), ("s:text-align-source=\"fix\"", "f:text-align=\"start\"", "", ""), ("s:text-align-source=\"fix\"", "f:text-align=\"start\" f:margin-left=\"5mm\"", "", ""),
            ("s:text-align-source=\"value-type\"", "", "", ""), ("s:vertical-align=\"middle\"", "", "", ""), ("s:rotation-angle=\"90\"", "", "", ""), ("f:padding=\"3mm\"", "", "", ""), ("s:print-content=\"false\"", "", "", ""), ("", "", "", "s:data-style-name=\"N9\""),
            ("", "", "", "s:parent-style-name=\"Larger\""), ("", "", "f:font-size=\"8pt\"", "s:parent-style-name=\"Larger\""),
        };
        static string Common(string name, (string Cell, string Paragraph, string Text, string More) look) => $"<s:style s:name=\"{name}\" s:family=\"table-cell\" {(look.More.Contains("parent", StringComparison.Ordinal) ? "" : "s:parent-style-name=\"Default\" ")}{look.More}>"
            + $"<s:table-cell-properties {look.Cell}/><s:paragraph-properties {look.Paragraph}/><s:text-properties {look.Text}/></s:style>";
        var rows = string.Concat(looks.Select((_, i) => Row("h", Text("word" + i, "own"), Value(100 + i, "own"))));
        var rules = "<calcext:conditional-formats>" + string.Concat(looks.Select((_, i) =>
            $"<calcext:conditional-format calcext:target-range-address=\"S.A{i + 1}:S.B{i + 1}\"><calcext:condition calcext:apply-style-name=\"Look{i}\" calcext:value=\"formula-is(1)\" calcext:base-cell-address=\"S.A{i + 1}\"/></calcext:conditional-format>")) + "</calcext:conditional-formats>";
        var own = Look("own", "s:vertical-align=\"top\" s:text-align-source=\"fix\" f:padding=\"1mm\"", "f:text-align=\"end\"", "f:font-size=\"12pt\"") + Column("c", "4cm") + Height("h", "1.8cm");
        var common = "<n:number-style s:name=\"N9\"><n:number n:decimal-places=\"2\" n:min-integer-digits=\"1\"/></n:number-style>" + Common("Larger", ("", "", "f:font-size=\"20pt\"", "s:parent-style-name=\"Default\"")) + string.Concat(looks.Select((l, i) => Common("Look" + i, l)));
        var file = Shared(Flat(Table(rows + rules, Default(2, "c")), own), common);
        Prints("what a condition's style changes", file, "word0@134.5 70.4;100@260.5 70.4;word1@112.7 128.6;101@247.2 128.6;word2@59.5 172.4;102@172.9 172.4;word3@73.7 223.4;103@187.1 223.4;word4@59.5 274.4;104@260.5 274.4;word5@134.5 341.4;105@260.5 341.4;106@278.1 385.5;word6@164.7 398.1;word7@128.9 433.1;107@254.9 433.1;word9@134.5 529.4;109,00@243.8 529.4;word10@101.5 587.6;110@247.2 587.6;word11@140.9 627.7;111@267.2 627.7");
        Prints("the same where the style all others stand on says more", Changed(file, ("style:name=\"Default\" style:family=\"table-cell\"/>", "style:name=\"Default\" style:family=\"table-cell\"><style:table-cell-properties style:vertical-align=\"middle\"/><style:text-properties fo:font-size=\"14pt\"/></style:style>")), "word0@129.0 87.0;100@257.2 87.0;word1@112.7 140.0;101@247.2 140.0;word2@59.5 189.0;102@172.9 189.0;word3@73.7 240.0;103@187.1 240.0;word4@59.5 291.0;104@257.2 291.0;word5@129.0 342.0;105@257.2 342.0;106@277.6 399.8;word6@164.2 407.2;word7@123.4 444.0;107@251.5 444.0;word9@129.0 546.0;109,00@237.7 546.0;word10@101.5 599.2;110@247.2 599.2;word11@140.9 645.8;111@267.2 645.8");

        // What a cell's own style does not print, and the first of two conditions that hold.
        Prints("contents that do not print", Flat(Table(Row("h", Text("seen"), Text("unseen", "un"), Value(7, "un"), Text("next")), Default(4, "c")), Column("c", "3cm") + Height("h", "1cm") + Look("un", "s:print-content=\"false\"")), "seen@57.6 81.8;next@312.7 81.8");
    }

    /// <summary>The fonts LibreOffice takes where a file names one nobody has: by the names of a list, old names, endings, words and the class. Texts from the right tell the width of their letters.</summary>
    void Substituted()
    {
        var faces = new (string Family, string Class)[]
        {
            ("'Nowhere 1', 'Courier New'", ""), ("'Nowhere 2', 'Nowhere 3', 'Times New Roman'", "swiss"), ("Courier", ""), ("'Lucida Typewriter'", ""), ("'MS Serif'", ""), ("'Tms Rmn'", ""), ("Helv", ""), ("'Arial CE'", ""), ("'Times New Roman CYR'", ""), ("'Courier New Greek'", ""),
            ("'Nowhere 4'", "roman"), ("'Nowhere 5'", "modern"), ("'Nowhere 6'", "swiss"), ("'Nowhere 7'", "decorative"), ("'Nowhere Serif'", ""), ("'Nowhere Mono'", ""), ("'Nowhere Sans'", "swiss"), ("'Nowhere Typewriter'", "roman"),
        };
        var file = Flat(Table(string.Concat(faces.Select((_, i) => Row("h", Text("Letters mmm iii " + i, "f" + i)))), Default(1, "c")),
            Column("c", "6cm") + Height("h", "0.6cm") + string.Concat(faces.Select((_, i) => Look("f" + i, "s:text-align-source=\"fix\"", "f:text-align=\"end\"", $"s:font-name=\"F{i}\""))));
        Prints("fonts that stand in for others", Changed(file, ("</office:font-face-decls>", string.Concat(faces.Select((f, i) =>
            $"<style:font-face style:name=\"F{i}\" svg:font-family=\"{f.Family}\"{(f.Class.Length > 0 ? $" style:font-family-generic=\"{f.Class}\"" : "")}/>")) + "</office:font-face-decls>")), "Letters mmm iii 0@123.7 69.6;Letters mmm iii 1@153.8 87.5;Letters mmm iii 2@123.7 103.6;Letters mmm iii 3@123.7 120.6;Letters mmm iii 4@153.8 138.4;Letters mmm iii 5@153.8 155.4;Letters mmm iii 6@149.6 172.3;Letters mmm iii 7@149.6 189.4;Letters mmm iii 8@153.8 206.3;Letters mmm iii 9@123.7 222.5;Letters mmm iii 10@148.8 240.2;Letters mmm iii 11@117.7 256.4;Letters mmm iii 12@144.0 274.2;Letters mmm iii 13@148.8 291.2;Letters mmm iii 14@148.8 308.2;Letters mmm iii 15@117.7 324.4;Letters mmm iii 16@144.0 342.1;Letters mmm iii 17@117.7 358.3");
    }

    /// <summary>Notes that show stand where the file says, moved as far as the corner of their cell, and not where their cell is hidden.</summary>
    void Noted()
    {
        const string common = "<d:marker d:name=\"Arrow\" v:viewBox=\"0 0 20 30\" v:d=\"M10 0l-10 30h20z\"/><s:style s:name=\"Note\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"solid\" d:fill=\"solid\" d:fill-color=\"#ffffc0\"/></s:style>";
        static string Shape(string name, string more, string vertical = "top") => $"<s:style s:name=\"{name}\" s:family=\"graphic\"><s:graphic-properties d:marker-start=\"Arrow\" d:marker-start-width=\"2mm\" d:auto-grow-width=\"false\" f:padding=\"1mm\" d:shadow=\"hidden\" d:textarea-vertical-align=\"{vertical}\" {more}/></s:style>";
        static string Note(string text, string? place, string look = "g") => $"<o:annotation o:display=\"true\" d:style-name=\"{look}\" {(place?.Split(' ') is [var x, var y, var w, var h] ? $"v:x=\"{x}mm\" v:y=\"{y}mm\" v:width=\"{w}mm\" v:height=\"{h}mm\"" : "")}>"
            + string.Concat(text.Split('\n').Select(p => $"<x:p>{p}</x:p>")) + "</o:annotation>";
        static string With(string cell, string note, string more = "") => $"<t:table-cell {more} o:value-type=\"string\">{note}<x:p>{cell}</x:p></t:table-cell>";
        var looks = Column("c", "2.2cm") + Height("h", "0.8cm") + Height("fit", "2cm", fitted: true) + Shape("g", "d:auto-grow-height=\"false\"") + Shape("low", "d:auto-grow-height=\"false\"", "bottom") + Shape("grown", "d:auto-grow-height=\"true\" f:min-height=\"1cm\"", "bottom") + Shape("tall", "d:auto-grow-height=\"true\" f:min-height=\"30mm\"", "bottom");
        byte[] File(params string[] rows) => Shared(Flat(Table(string.Concat(rows), Default(7, "c")), looks), common);
        // Two rows that say two centimeters and are half a one high: all below them has moved up.
        Prints("a note whose cell has moved", File(Row("fit", Text("a")) + Row("fit", Text("b")) + Row("h", Text("c"), With("d", Note("moved", "50 45 30 10")))), "a@57.6 66.4;b@57.6 79.1;c@57.6 101.8;d@119.9 101.8;moved@198.4 107.1");
        Prints("notes of hidden cells", File(Row("h", Text("a"), With("b", Note("shown", "50 5 25 8"))) + $"<t:table-row t:style-name=\"h\" t:visibility=\"collapse\">{With("c", Note("hidden", "80 5 25 8"))}</t:table-row>" + Row("h", Text("d"), Text("e"))), "a@57.6 76.2;b@119.9 76.2;shown@198.4 81.5;d@57.6 98.9;e@119.9 98.9");
        // One that moved up with its cell does not leave the sheet.
        Prints("notes without a place, and at the sheet's edge", File(Row("fit", Text("a")) + Row("fit", Text("b")) + Row("h", Text("c"), With("d", Note("nowhere", null))) + Row("h", Text("e"), Text("f"), Text("g"), With("h", Note("above", "95 15 25 8")))), "a@57.6 66.4;nowhere@198.3 67.3;above@325.9 67.3;b@57.6 79.1;c@57.6 101.8;d@119.9 101.8;e@57.6 124.4;f@119.9 124.4;g@182.3 124.4;h@244.6 124.4");
        // A box whose text stands at its bottom grows upwards; what the file says to be its least height counts for nothing.
        Prints("notes that grow", File(Row("h", Text("a"), With("b", Note("fixed", "50 5 20 8", "low"))) + Row("h", Text("c")) + Row("h", Text("d"), With("e", Note("some words that need more lines", "50 25 20 8", "grown")))
            + Row("h", Text("f")) + Row("h", Text("g")) + Row("h", Text("h")) + Row("h", Text("i"), With("j", Note("small", "80 60 20 8", "tall")))), "a@57.6 76.2;b@119.9 76.2;fixed@198.4 90.9;c@57.6 98.9;some@198.4 107.8;words@198.4 121.1;that@230.7 121.1;d@57.6 121.6;e@119.9 121.6;need@198.4 134.3;more@224.0 134.3;f@57.6 144.2;lines@198.4 147.6;g@57.6 166.9;h@57.6 189.6;i@57.6 212.3;j@119.9 212.3;small@283.4 246.8");
        Prints("the note of a joined cell", File(Row("h", With("a", Note("joined", "70 15 25 8"), "t:number-columns-spanned=\"2\" t:number-rows-spanned=\"2\"") + "<t:covered-table-cell/>", Text("b")) + Row("h", "<t:covered-table-cell t:number-columns-repeated=\"2\"/>", Text("c"))), "b@182.3 76.2;a@57.6 98.9;c@182.3 98.9;joined@255.1 109.8");
    }

    /// <summary>The arrows and circles of the auditing commands make pages as other things do.</summary>
    void Traced()
    {
        static string Formula(string formula, string marks) => $"<t:table-cell t:formula=\"{formula}\" o:value-type=\"float\" o:value=\"0\"><t:detective>{marks}</t:detective></t:table-cell>";
        using var book = Opened(Flat(Table(Row("h", Text("a")) + "<t:table-row t:number-rows-repeated=\"60\"><t:table-cell/></t:table-row>" + Row("h", "<t:table-cell><t:detective><t:highlighted-range t:marked-invalid=\"true\"/></t:detective></t:table-cell>"), Default(3, "c"), "Circled")
            + Table(Row("h", Text("a")) + "<t:table-row t:number-rows-repeated=\"60\"><t:table-cell/></t:table-row>" + Row("h", "<t:table-cell/>"), Default(3, "c"), "Plain")
            + Table(Row("h", Text("a"), Formula("of:=SUM([.B70:.B71])", "<t:highlighted-range t:cell-range-address=\"Traced.B70:Traced.B71\" t:direction=\"from-another-table\"/><t:highlighted-range t:cell-range-address=\"Traced.B70:Traced.B71\" t:direction=\"from-same-table\"/>")), Default(3, "c"), "Traced"),
            Column("c", "2cm") + Height("h", "0.6cm")));
        Is("Pages of circles and arrows", "2 1 2", Taken(book));
    }
}
