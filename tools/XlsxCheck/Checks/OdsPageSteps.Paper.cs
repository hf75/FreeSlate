using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

public sealed partial class OdsPageSteps
{
    /// <summary>The page of <see cref="Flat"/>, with words of its own in place of others.</summary>
    static byte[] Changed(byte[] file, params (string From, string To)[] words) => Encoding.UTF8.GetBytes(words.Aggregate(Encoding.UTF8.GetString(file), (text, word) => text.Replace(word.From, word.To, StringComparison.Ordinal)));

    /// <summary>How many pages each sheet of a workbook takes.</summary>
    static string Taken(Workbook book) => string.Join(' ', book.Sheets.Select(sheet => book.Pages(sheet.Name).Count));

    /// <summary>A cell joined with those right of it and below it, and what it covers in its own row.</summary>
    static string Joined(string content, int columns, int rows = 1, string? look = null) =>
        $"<t:table-cell{(look == null ? "" : $" t:style-name=\"{look}\"")} t:number-columns-spanned=\"{columns}\" t:number-rows-spanned=\"{rows}\"{(content.Length > 0 ? " o:value-type=\"string\"" : "")}>{(content.Length > 0 ? $"<x:p>{content}</x:p>" : "")}</t:table-cell>"
        + (columns > 1 ? $"<t:covered-table-cell t:number-columns-repeated=\"{columns - 1}\"/>" : "");

    static string Empties(int count) => $"<t:table-cell t:number-columns-repeated=\"{count}\"/>";

    /// <summary>Joined cells over the edges of pages, headers beside those of the first page, words of formats in their language.</summary>
    void Paper()
    {
        var sizes = Column("c", "3cm") + Height("r", "0.6cm") + Height("high", "3cm") + Look("m", "s:text-align-source=\"fix\" s:vertical-align=\"middle\"", "f:text-align=\"center\"") + Look("e", "s:text-align-source=\"fix\"", "f:text-align=\"end\"");
        // The text of joined cells is laid out in all of them, and every page shows its part.
        Prints("joined cells over the edge of a page", Flat(Table(Row("r", Text("a"), Joined("one two three four five six seven eight nine ten eleven twelve", 6, 1, "m")) + Row("r", Text("b"), Joined("to the right", 6, 1, "e")) + Row("r", Text("c")), Default(8, "c")), sizes), "one two three four five six seven eight nine ten eleven twelve@262.0 68.5;a@57.6 70.4;b@57.6 87.5;c@57.6 104.4|one two three four five six seven eight nine ten eleven twelve@-163.2 68.5;to the right@178.6 87.5");
        Prints("joined cells over the end of a page", Flat(Table(Row("high", Joined("one", 1, 10, "m"), Text("x")) + string.Concat(Enumerable.Range(2, 9).Select(i => $"<t:table-row t:style-name=\"high\"><t:covered-table-cell/>{Text("x" + i)}</t:table-row>")), Default(2, "c")), sizes), "x@142.7 138.6;x2@142.7 223.6;x3@142.7 308.6;x4@142.7 393.7;x5@142.7 478.7;one@90.8 485.3;x6@142.7 563.8;x7@142.7 648.8;x8@142.7 733.8|one@90.8 -195.0;x9@142.7 138.6;x10@142.7 223.7");
        // Within what prints they make the pages count which the columns of their first row reach from another page, also where they hold nothing; beyond it only with a text.
        using (var book = Opened(Flat(string.Concat(new[] { Row("r", Text("a"), Joined("", 7), Empties(2), Text("far")), Row("r", Text("a"), Empties(9), Text("far")), Row("r", Text("a"), Joined("", 7)), Row("r", Text("a"), Joined("b", 7)) }
            .Select((row, i) => Table(row, Default(12, "c"), "S" + i))), sizes)))
            Is("Pages joined cells reach", "3 2 1 2", Taken(book));

        // A band whose room the page does not say shows all the same where the file has words of their own for the first page or the left ones (LibreOffice then gives the band all of the page, which nobody can have meant).
        const string words = "<s:header><x:p>head</x:p></s:header>{0}<s:footer><x:p>foot</x:p></s:footer>{1}";
        foreach (var (what, header, footer, wanted) in new[] { ("the first page's header is off", "<s:header-first s:display=\"false\"/>", "", "head@286.6 67.2;a@57.6 87.6"), ("the first page's footer is off", "", "<s:footer-first s:display=\"false\"/>", "a@57.6 66.4;foot@289.3 781.7"),
            ("the first page has a header", "<s:header-first><x:p>1st</x:p></s:header-first>", "", "1st@291.0 67.2;a@57.6 87.6"), ("left pages have a footer", "", "<s:footer-left><x:p>left</x:p></s:footer-left>", "a@57.6 66.4;foot@289.3 781.7") })
            Placed("Bands without a room where " + what, Pages(Opened(Flat(Table(Row(null, Text("a"))), master: string.Format(CultureInfo.InvariantCulture, words, header, footer)))), wanted);

        // Numbers, logical values and months in the words of the language their format names.
        static string In(string language, string country) => $"n:language=\"{language}\" n:country=\"{country}\"";
        const string number = "<n:number n:decimal-places=\"2\" n:min-integer-digits=\"1\" n:grouping=\"true\"/>", month = "<n:month n:style=\"long\" n:textual=\"true\"/>", brief = "<n:month n:textual=\"true\"/>";
        (string Language, string Country)[] places = [("de", "CH"), ("fr", "FR"), ("en", "IN"), ("pl", "PL"), ("es", "ES"), ("cs", "CZ"), ("ru", "RU"), ("fi", "FI"), ("de", "DE")];
        var formats = string.Concat(places.Select((p, i) => $"<n:number-style s:name=\"N{i}\" {In(p.Language, p.Country)}>{number}</n:number-style><n:boolean-style s:name=\"B{i}\" {In(p.Language, p.Country)}><n:boolean/></n:boolean-style>"
            + $"<n:date-style s:name=\"D{i}\" {In(p.Language, p.Country)}><n:day/><n:text>. </n:text>{month}</n:date-style><n:date-style s:name=\"E{i}\" {In(p.Language, p.Country)}>{month}<n:text> </n:text><n:year n:style=\"long\"/></n:date-style>"
            + $"<n:date-style s:name=\"F{i}\" {In(p.Language, p.Country)}>{brief}<n:text> </n:text><n:year/></n:date-style>" + string.Concat("NBDEF".Select(kind => Look($"{kind}{i}", "", "", "", $"s:data-style-name=\"{kind}{i}\"")))));
        const string march = "o:value-type=\"date\" o:date-value=\"2023-03-04\"";
        Prints("formats in the words of their language", Flat(Table(string.Concat(places.Select((_, i) => Row("r", Value(1234567.891, $"N{i}"), $"<t:table-cell t:style-name=\"B{i}\" o:value-type=\"boolean\" o:boolean-value=\"true\"/>",
            $"<t:table-cell t:style-name=\"D{i}\" {march}/>", $"<t:table-cell t:style-name=\"E{i}\" {march}/>", $"<t:table-cell t:style-name=\"F{i}\" {march}/>"))), Default(5, "c")), sizes + formats), "1'234'567.89@84.1 70.4;WAHR@195.1 70.4;4. März@277.4 70.4;März 2023@348.6 70.4;Mär 23@449.8 70.4;1 234 567,89@82.3 87.5;VRAI@202.4 87.5;4. mars@277.4 87.5;mars 2023@348.6 87.5;mars 23@444.7 87.5;12,34,567.89@82.3 104.4;TRUE@198.5 104.4;4. March@271.9 104.4;March 2023@343.1 104.4;Mar 23@449.8 104.4;1 234 567,89@82.3 121.4;PRAWDA@181.8 121.4;4. marca@271.9 121.4;marzec 2023@338.0 121.4;III 23@458.6 121.4;1.234.567,89@82.3 138.4;VERDADERO@162.4 138.4;4. marzo@271.9 138.4;marzo 2023@343.1 138.4;mar 23@449.8 138.4;1 234 567,89@82.3 155.4;PRAVDA@184.6 155.4;4. března@269.2 155.4;březen 2023@340.3 155.4;III 23@458.6 155.4;1 234 567,89@82.3 172.3;ИСТИНА@184.1 172.3;4. марта@271.6 172.3;Март 2023@346.8 172.3;мар 23@448.9 172.3;1 234 567,89@82.3 189.4;TOSI@202.4 189.4;4. maaliskuuta@246.4 189.4;maaliskuu 2023@325.8 189.4;maalis 23@438.0 189.4;1.234.567,89@82.3 206.3;WAHR@195.1 206.3;4. März@277.4 206.3;März 2023@348.6 206.3;Mär 23@449.8 206.3");
        // A currency's sign has a language of its own beside that of its format.
        Prints("a currency in another language, and the nearest fractions", Flat(Table(Row("r", Value(1234.5, "K"), Value(-1234.5, "K"), Value(0.375, "Q"), Value(2.0 / 9, "Q"), Value(0.33, "Q")), Default(5, "c")),
            sizes + $"<n:currency-style s:name=\"KK\" {In("en", "GB")}>{number}<n:text> </n:text><n:currency-symbol {In("fr", "FR")}>€</n:currency-symbol></n:currency-style><n:number-style s:name=\"QQ\"><n:fraction n:min-integer-digits=\"0\" n:min-numerator-digits=\"1\" n:min-denominator-digits=\"1\"/></n:number-style>"
            + Look("K", "", "", "", "s:data-style-name=\"KK\"") + Look("Q", "", "", "", "s:data-style-name=\"QQ\"")), "1,234.50 €@93.5 70.4;-1,234.50 €@175.1 70.4;3/8@296.9 70.4;2/9@382.0 70.4;1/3@466.9 70.4");

        // How many decimals a number without a format of its own has at most is for the default style to say.
        double[] values = [1.0 / 3, 12345.678, 2, -0.004, 1.5e15, 1.23456e16];
        Prints("numbers with at most two decimals", Changed(Flat(Table(string.Concat(values.Select(v => Row("r", Value(v), $"<t:table-cell o:value-type=\"percentage\" o:value=\"{v.ToString("R", CultureInfo.InvariantCulture)}\" t:style-name=\"P\"/>"))), Default(2, "c")),
            sizes + "<n:percentage-style s:name=\"PP\"><n:number n:min-integer-digits=\"1\"/><n:text>%</n:text></n:percentage-style>" + Look("P", "", "", "", "s:data-style-name=\"PP\"")), ("<style:default-style style:family=\"table-cell\">", "<style:default-style style:family=\"table-cell\"><style:table-cell-properties style:decimal-places=\"2\"/>")), "0,33@121.3 70.4;33,33%@191.8 70.4;12345,68@99.0 87.5;1234567,8%@169.6 87.5;2@135.2 104.4;200%@200.2 104.4;0@135.2 121.4;-0,4%@199.6 121.4;1,50E+15@97.7 138.4;1,50E+17%@173.8 138.4;1,23E+16@97.7 155.4;1,23E+18%@173.8 155.4");

        // A formula that gives an empty text says so by a paragraph, one that nobody calculated has none.
        Prints("formulas whose result is an empty text", Flat(Table(Row("r", "<t:table-cell t:formula=\"of:=IF([.C1]=1;&quot;&quot;;5)\"><x:p/></t:table-cell>", "<t:table-cell t:formula=\"of:=[.C1]*2\"/>", Value(1)), Default(3, "c")), sizes), "2@220.2 70.4;1@305.3 70.4");

        // An object the file does not hold takes its room all the same, a picture that is missing prints nothing.
        static string Object(string inner, double x) => string.Create(CultureInfo.InvariantCulture, $"<t:shapes><d:frame v:x=\"{x}cm\" v:y=\"0.5cm\" v:width=\"2cm\" v:height=\"1cm\">{inner}</d:frame></t:shapes>");
        const string link = "xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"";
        using (var book = Opened(Flat(string.Concat(new[] { ($"<d:object xlink:href=\"./Object 1\" {link}/>", 20.0), ($"<d:object xlink:href=\"./Object 1\" {link}/>", 2.0), ($"<d:image xlink:href=\"Pictures/none.png\" {link}/>", 20.0), ("<d:image/>", 20.0) }
            .Select((o, i) => $"<t:table t:name=\"S{i}\" t:style-name=\"ta\">{Object(o.Item1, o.Item2)}{Default(9, "c")}{Row("r", Text("a"))}</t:table>")), sizes)))
        {
            Is("Pages of what is missing", "2 1 2 2", Taken(book));
            Is("What missing pictures print", "", string.Join(' ', book.Pages().SelectMany(page => All(page.Items)).Where(item => item is PictureItem or ShapePathItem { Fill: not (null or FreeSlate.Drawing.NoFill) } or ShapePathItem { Outline: not null }).Select(item => item.GetType().Name)));
        }
    }

    /// <summary>Everything drawn on a page, with what holds other things.</summary>
    static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is IHoldsItems held ? All(held.Items).Prepend(item) : [item]);

    /// <summary>Where the lines of wrapped cells end, how high they make their rows, letters below one another, tabs and texts that reach the next page.</summary>
    void Wrapped()
    {
        var looks = Look("w", "f:wrap-option=\"wrap\"") + Look("wi", "f:wrap-option=\"wrap\" s:text-align-source=\"fix\"", "f:text-align=\"start\" f:margin-left=\"0.5cm\"") + Look("wp", "f:wrap-option=\"wrap\" f:padding=\"0.2cm\"") + Look("we", "f:wrap-option=\"wrap\" s:text-align-source=\"fix\"", "f:text-align=\"end\"")
            + Look("wc", "f:wrap-option=\"wrap\" s:text-align-source=\"fix\"", "f:text-align=\"center\"") + Look("wt", "f:wrap-option=\"wrap\" s:rotation-angle=\"45\" s:rotation-align=\"none\"") + Look("wu", "f:wrap-option=\"wrap\" s:rotation-angle=\"90\"") + Look("s", "s:direction=\"ttb\"") + Look("sm", "s:direction=\"ttb\" f:wrap-option=\"wrap\" s:vertical-align=\"middle\"")
            + Column("c", "3cm") + Column("n", "1.7cm") + Height("f", "0.5cm", fitted: true) + Height("h", "2.5cm");
        // Lines end behind slashes, dashes and signs of the like, at the last place that fits.
        string[] texts = ["either/or/neither/nor/both", "well-known-by-everybody-here", "C:\\Users\\Public\\Documents", "one,two,three:four.five!six?", "a+b=c&amp;d%e$f#g*h(i)j[k]l{m}n", "1234567-1234567-1234567", "http://example.org/a/long/way/to/go"];
        Prints("where wrapped lines end", Flat(Table(string.Concat(texts.Select(t => Row("f", Text(t, "w"), Text("x")))), Default(2, "c")), looks), "either/or/neither/@57.6 66.2;nor/both@57.6 77.4;x@142.7 77.4;well-known-by-@57.6 90.0;everybody-here@57.6 101.2;x@142.7 101.2;C:@57.6 113.9;\\Users\\Public\\Doc@57.6 125.0;uments@57.6 136.2;x@142.7 136.2;one,two,three:four@57.6 148.9;.five!six?@57.6 160.1;x@142.7 160.1;a+b=c&d%e$f#g*@57.6 172.8;h(i)j[k]l{m}n@57.6 184.0;x@142.7 184.0;1234567-@57.6 196.6;1234567-1234567@57.6 207.7;x@142.7 207.7;http://example.org/@57.6 231.6;a/long/way/to/go@57.6 242.8;x@142.7 242.8");
        // Rows are as high as the lines they would have on a screen, joined cells and cells with an indent or paddings among them.
        const string many = "Several words that need some lines in a cell";
        Prints("rows as high as wrapped cells", Flat(Table(Row("f", Text(many, "w"), Text("a")) + Row("f", Text(many, "wi"), Text("b")) + Row("f", Text(many, "wp"), Text("c")) + Row("f", Text(many, "wt"), Text("d")) + Row("f", Text(many, "wu"), Text("e"))
            + Row("f", Text("x"), Joined(many + " " + many, 2, 1, "w")) + Row("f", Text("last")), Default(3, "c")), looks), "Several words that@57.6 66.2;need some lines@57.6 77.4;in a cell@57.6 88.6;a@142.7 88.6;Several words@71.8 101.3;that need@71.8 112.4;some lines in a@71.8 123.6;cell@71.8 134.8;b@142.7 134.8;Several words@62.3 151.8;that need some@62.3 163.0;lines in a cell@62.3 174.1;c@142.7 178.8;Several words@64.0 223.3;that need some@71.9 231.1;d@142.7 238.4;lines in a cell@79.8 239.0;e@142.7 430.9;Several words that need some lines in a@66.6 433.0;cell@77.8 433.0;Several words that need some lines@142.7 443.6;in a cell Several words that need@142.7 454.8;x@57.6 466.0;some lines in a cell@142.7 466.0;last@57.6 478.8");
        // Beside the button of a filter there is less room, a hidden column counts with its own width.
        Prints("wrapped cells beside a button and in a hidden column", Flat($"<t:table t:name=\"S\" t:style-name=\"ta\"><t:table-column t:style-name=\"c\"/><t:table-column t:style-name=\"c\"/><t:table-column t:style-name=\"n\" t:visibility=\"collapse\"/>"
            + Row("f", Text("Sorted by name", "w"), Text("plain"), Text("one two three four five six", "w")) + Row("f", Text("Sorted by name", "w"), Text("a")) + Row("f", Text("x")) + "</t:table><t:database-ranges><t:database-range t:name=\"F\" t:target-range-address=\"S.A1:S.B3\" t:display-filter-buttons=\"true\"/></t:database-ranges>", looks), "Sorted by name@57.6 88.6;plain@142.7 88.6;Sorted by name@57.6 101.4;a@142.7 101.4;x@57.6 114.1");
        // Blanks at the ends of lines.
        const string wide = "one two three <x:s x:c=\"6\"/>four five six<x:s x:c=\"3\"/>";
        Prints("blanks at the ends of lines", Flat(Table(Row("h", Text(wide, "w"), Text(wide, "we"), Text(wide, "wc")) + Row("h", Text("end<x:s x:c=\"4\"/>", "we"), Text("end<x:s x:c=\"4\"/>", "wc")), Default(3, "n")), looks), "one two@57.6 90.8;one two@117.0 90.8;one two@159.6 90.8;three@57.6 102.0;three@112.6 102.0;three@165.7 102.0;four five@57.6 113.2;four five@116.4 113.2;four five@159.4 113.2;six@57.6 124.3;six@131.5 124.3;six@171.1 124.3;end@76.1 195.2;end@115.0 195.2");
        // Letters below one another, each in the middle of its column.
        Prints("letters one below the other", Flat(Table(Row("h", Text("stack", "s"), Text("Wide\nil", "s"), Text("one two", "sm"), Value(125, "s")) + Row("f", Text("up", "s"), Text("x")), Default(4, "c")), looks), "o@228.9 62.0;W@143.2 68.5;n@228.9 73.1;s@58.1 79.6;i@146.8 79.6;e@228.9 84.3;t@59.3 90.8;d@145.2 90.8;a@57.9 102.0;e@145.2 102.0;1@388.1 102.0;t@230.3 106.6;c@58.1 113.1;i@146.8 113.1;2@388.1 113.1;w@228.0 117.8;k@58.1 124.3;l@146.8 124.3;5@388.1 124.3;o@228.9 128.9;u@57.9 137.0;p@57.9 148.2;x@142.7 148.2");
        // Tabs lead to the next place 7.2 millimeters apart, but take no room in a single line that has enough.
        const string tab = "<x:tab/>";
        Prints("tabs in cells", Flat(Table(Row("f", Text($"a{tab}b"), Text("-")) + Row("f", Text($"a{tab}b\nccccc{tab}{tab}d"), Text("-")) + Row("f", Text($"a{tab}b and more words to wrap{tab}c", "w"), Text("-")) + Row("f", Text($"a{tab}b\nc", "we"), Text("-")), Default(2, "c")), looks), "ab@57.6 66.4;-@142.7 66.4;a@57.6 79.0;b@78.0 79.0;ccccc@57.6 90.1;d@118.8 90.1;-@142.7 90.1;a@57.6 91.7;b and more@78.0 91.7;words to wrap@57.6 102.8;c@57.6 114.0;-@142.7 114.0;a@114.7 126.7;b@135.1 126.7;c@135.8 137.9;-@142.7 137.9");
        // What lies between a text and its cell's edge counts for the pages it reaches.
        var reach = Column("two", "2cm") + Look("p", "f:padding=\"0.35cm\"") + Look("i", "s:text-align-source=\"fix\"", "f:text-align=\"start\" f:margin-left=\"0.5cm\"") + Look("m", "s:text-align-source=\"fix\"", "f:text-align=\"center\"");
        string[] cells = [Text("alpha beta gamma delta"), Text("alpha beta gamma delta", "p"), Text("alpha beta gamma delta", "i"), Text("alpha beta gamma delta epsilon", "m"), Text("alpha beta gamma delta epsilon zeta eta", "m")];
        using var book = Opened(Flat(string.Concat(cells.Select((cell, i) => Table(Row(null, Empties(6), cell), Default(16, "two"), "S" + i))), reach));
        Is("Pages of texts that reach the next one", "1 2 2 1 2", Taken(book));
    }
}
