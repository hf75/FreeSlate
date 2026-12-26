using System.Globalization;
using System.Text;

namespace XlsxCheck.Mashup;

/// <summary>PDFs for the questions of <c>Pdf.Tables</c>: small ones with texts and lines at places that are known, one page for each rule.</summary>
static class MashupPdfs
{
    static readonly string[][] People = [["Name", "City", "Amount"], ["Anna", "Berlin", "12"], ["Bert", "Hamburg", "345"], ["Carla", "Munich", "6"]];
    static readonly string[][] More = [["Name", "City", "Amount"], ["Dora", "Kiel", "78"], ["Emil", "Ulm", "9"]];
    static readonly double[] Lines = [65, 185, 305, 425], Places = [70, 190, 310];
    static readonly string[] Words = ["This is a paragraph of words that runs over the page and holds no table at all.", "It has a second line, which is shorter,", "and a third line that ends it all with a few more words to fill."];

    public static void Make(string folder)
    {
        Save("tables", Tables());
        Save("frames", Frames());
        Save("texts", Texts());
        // Tables from the foot of a page to the head of the next.
        Save("pages-same", [Framed(At(750, People)), Framed(At(60, More))]);
        Save("pages-other", [Framed(At(750, People)), Framed(At(60, More[1..]))]);
        Save("pages-high", [At(100, People), At(100, More)]);
        Save("pages-three", [At(750, People), At(60, More), At(60, [People[0], ["Fred", "Jena", "5"]])]);
        Save("pages-many", [At(750, People), .. Enumerable.Range(0, 3).Select(i => At(60, [People[0], .. Enumerable.Range(0, 45).Select(r => new[] { $"Name {i}-{r}", "City", $"{r}" })]))]);
        Page Headed(int y, string[][] rows, string number) => Framed(At(y, rows)).Text(70, 40, "Head of the page").Text(300, 820, number);
        Save("pages-numbered", [Headed(700, People, "1"), Headed(100, More, "2")]);

        void Save(string name, IReadOnlyList<Page> pages) => File.WriteAllBytes(Path.Combine(folder, name + ".pdf"), Write(pages));
    }

    static Page At(double y, string[][] rows, double pitch = 16) => new Page().Rows(Places, y, rows, pitch);

    /// <summary>Lines round rows that are 16 points high.</summary>
    static Page Framed(Page page) => page.Frame(Lines, [.. Enumerable.Range(0, (int)Math.Round((page.Last - page.First) / 16) + 2).Select(i => page.First - 12 + 16 * i)]);

    /// <summary>Texts below and beside each other without lines round them.</summary>
    static List<Page> Tables()
    {
        // Numbers at the right, some of them missing.
        var prices = new Page();
        string?[][] rows = [["Item", "Pieces", "Price"], ["Apples", "12", "1.20"], ["Pears", null, "0.80"], [null, "7", "10.55"], ["Plums", "123", null]];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < 3; c++)
            {
                if (rows[r][c] is { } text)
                    prices.Text(new[] { 70, 250, 330 }[c], 100 + 16 * r, text, isRight: c > 0);
            }
        }
        var ruled = At(100, People);
        foreach (var y in new[] { 88, 104, 152 })
            ruled.Line(65, y, 365, y);
        var column = new Page();
        string[] news = ["Words in the first column go on", "for many lines, one below the", "other, and reach the end of the", "page before the second column", "begins at the top again with", "more of the same words."];
        return
        [
            At(100, People),
            new Page().Lines(70, 100, Words, 14),
            new Page().Text(70, 60, "A heading over the table", 18).Lines(70, 90, Words, 14).Rows(Places, 160, People).Lines(70, 250, Words, 14),
            new Page(),
            At(100, People).Rows([70, 160, 250], 300, [["x", "y", "z"], ["1", "2", "3"], ["4", "5", "6"]]),
            prices,
            ruled,
            // A cell that goes on in the next line.
            At(100, [["Name", "Words", "Amount"], ["Anna", "A long text that", "12"], ["", "goes on below", ""], ["Bert", "short", "345"], ["Carla", "another text", "6"]], 12),
            At(100, [["Name", "Words", "Amount"], ["Anna", "A long text that", "12"], ["", "goes on below", ""], ["Bert", "short", "345"], ["Carla", "another text", "6"]], 14),
            // Rows far apart, and too far.
            At(100, People, 40),
            At(100, People, 60),
            At(100, [["a1", "b1"], ["a2", "b2"]]),
            At(100, [["a1", "b1", "c1"]]),
            At(100, [["a1"], ["a2"], ["a3"]]),
            // Lines whose texts stand a little higher or lower than the others.
            new Page().Rows([70, 310], 100, [.. People.Select(p => new[] { p[0], p[2] })], 24).Rows([190], 106, [.. People.Select(p => new[] { p[1] })], 24),
            new Page().Rows([70, 310], 100, [.. People.Select(p => new[] { p[0], p[2] })], 24).Rows([190], 109, [.. People.Select(p => new[] { p[1] })], 24),
            // A title over some of the columns, a list, a form, a text in two columns.
            At(100, People[..3]).Text(75, 84, "A title that stands over some columns"),
            new Page().Rows([70, 90], 100, [["1.", "First thing"], ["2.", "Second thing"]]).Rows([70, 115], 132, [["3.", "Third thing"], ["4.", "Fourth thing"]]),
            new Page().Rows([70, 170], 100, [["Name:", "Anna Berg"], ["Street:", "Long Road 5"], ["City:", "12345 Berlin"], ["Phone:", "030 123456"]]),
            column.Lines(70, 100, news, 12).Lines(320, 100, news, 12),
            // Points that lead to a number, enough of them and too few.
            new Page().Text(70, 60, "Contents of all").Lines(70, 100, [.. new[] { "one 2", "two 5", "six 7" }.Select(t => $"Chapter {t[..3]} {new string('.', 60)} {t[4..]}")], 16),
            new Page().Text(70, 60, "Contents of all").Lines(70, 100, [.. new[] { "one 2", "two 5", "six 7" }.Select(t => $"Chapter {t[..3]} .... {t[4..]}")], 16),
        ];
    }

    /// <summary>Cells within lines.</summary>
    static List<Page> Frames()
    {
        var merged = At(116, People[1..]).Text(200, 100, "All of them");
        foreach (var y in new[] { 88, 104, 120, 136, 152 })
            merged.Line(65, y, 365, y);
        merged.Line(65, 88, 65, 152).Line(365, 88, 365, 152).Line(185, 104, 185, 152).Line(305, 104, 305, 152);
        var below = At(100, [People[0], People[1], ["", "Hamburg", "345"], People[3]]);
        foreach (var y in new[] { 88, 104, 136, 152 })
            below.Line(65, y, 365, y);
        below.Line(185, 120, 365, 120);
        foreach (var x in new[] { 65, 185, 305, 365 })
            below.Line(x, 88, x, 152);
        var tight = new Page().Frame([65, 100, 135, 170], [88, 104, 120, 136]);
        for (var i = 0; i < 9; i++)
            tight.Text(98 + 35 * (i % 3), 100 + 16 * (i / 3), "abcdef", isRight: true);
        string[][] holes = [People[0], ["Anna", "", "12"], ["Bert", "Hamburg", ""], ["", "Munich", "6"]];
        var (shaded, thin) = (new Page(), At(100, holes));
        for (var i = 0; i < 12; i++)
            shaded.Box(65 + 120 * (i % 3), 88 + 16 * (i / 3), 120, 16, (i % 3 + i / 3) % 2 == 0 ? 0.8 : 0.9);
        shaded.Rows(Places, 100, holes);
        foreach (var y in new[] { 88, 104, 120, 136, 152 })
            thin.Box(65, y, 360, 0.5, 0);
        foreach (var x in Lines)
            thin.Box(x, 88, 0.5, 64.5, 0);
        string[] others = ["Another one stands beside it", "with lines at the same heights", "but not as many of them, or"];
        Page Beside(params string[] first) => new Page().Frame([65, 225, 385], [88, 104, 146]).Text(70, 100, "First").Text(230, 100, "Second").Lines(70, 116, first, 12).Lines(230, 116, others, 12);
        return
        [
            Framed(At(100, People)),
            merged,
            below,
            new Page().Frame(Lines, [88, 120, 152, 184]).Rows(Places, 100, People[..3], 32).Rows([70], 112, [["more"], ["more"], ["more"]], 32),
            Framed(At(100, [People[0], ["", "Berlin", "12"], ["", "", ""], People[3]])),
            tight,
            Framed(At(100, People[..3])).Text(110, 100, "near"),
            Framed(At(100, People[..3])).Text(140, 100, "far"),
            Beside("1,234.50", "12.00", "7.25"),
            Beside("2024-01-02", "2024-01-03", "2024-02-03"),
            Beside("red one", "blue", "green ones"),
            Beside("1.", "2.", "3."),
            Beside("x", "-", "x"),
            Beside("an exam-", "ple of it"),
            // Boxes round a text, round a table, round the page.
            new Page().Frame([65, 200], [88, 132]).Lines(70, 100, ["The first line in a box", "and a second line in it", "and the third"], 12),
            new Page().Frame([65, 365], [88, 136]).Rows([70, 190, 310], 100, People[..3], 14),
            new Page().Frame([40, 555], [40, 800]).Text(70, 70, "A heading of the page", 14).Lines(70, 100, ["The first line in a box", "and a second line in it", "and the third"], 12).Rows(Places, 160, People[..3]),
            // A frame in a cell of another, texts beside a frame, a head above it and a sum below.
            new Page().Frame([65, 305, 425], [88, 160]).Text(70, 100, "before").Frame([75, 135, 195], [106, 122, 138]).Rows([80, 140], 118, [["a", "b"], ["c", "d"]]).Text(70, 154, "behind").Text(310, 100, "right"),
            new Page().Frame([65, 125, 185], [88, 104, 120]).Rows([70, 130], 100, [["a", "b"], ["c", "d"]]).Text(300, 100, "beside it").Text(300, 116, "and once more"),
            new Page().Frame([65, 185, 305, 365], [104, 120, 136]).Rows(Places, 100, People[..3]).Text(70, 148, "Sum").Text(310, 148, "357"),
            shaded,
            thin,
            // Two frames of other columns, with words between them.
            Framed(At(100, People[..2])).Text(70, 150, "Words between the tables that run over the whole of the page")
                .Frame([65, 125, 245, 300, 425], [188, 204, 220]).Rows([70, 130, 250, 305], 200, [["a", "b", "c", "d"], ["e", "", "g", "h"]]),
            // A number below a frame, in the middle of a column and between two.
            Framed(At(100, People[..2])).Text(240, 400, "1"),
            Framed(At(100, People[..2])).Text(300, 400, "1"),
            Framed(At(100, People[..2])).Text(500, 400, "1"),
            // A picture in a cell and one beside a text.
            Framed(At(100, [People[0], ["", "Berlin", "12"]])).Picture(90, 107, 10, 10),
            At(100, People[..2]).Picture(90, 200, 60, 40).Text(200, 220, "beside a picture"),
        ];
    }

    /// <summary>Single texts: what belongs together on a line.</summary>
    static List<Page> Texts()
    {
        var loose = new Page();
        var x = 70.0;
        foreach (var word in "some words that have no signs between them".Split(' '))
        {
            loose.Text(x, 100, word);
            x += Page.Width(word, 10) + 2.5;
        }
        const string marked = "Text with a mark";
        var end = 70 + Page.Width(marked, 10);
        return
        [
            loose,
            new Page().Text(70, 100, marked).Text(end, 96, "1", 7).Text(end + Page.Width("1", 7), 100, " and more"),
            new Page().Text(70, 100, "H").Text(70 + Page.Width("H", 10), 102, "2", 6).Text(70 + Page.Width("H", 10) + Page.Width("2", 6), 100, "O"),
            new Page().Text(70, 96, "1", 6).Text(74, 100, "The text of a note at the foot of a page"),
            // Letters of two sizes on one line, and lines nearer than letters are high.
            new Page().Text(70, 100, "small").Text(200, 100, "large", 20).Text(70, 130, "second").Text(200, 130, "row"),
            new Page().Rows([70, 170], 100, [["abc0", "def0"], ["abc1", "def1"], ["abc2", "def2"]], 8),
            // Words written twice to look bold, and a text that goes up the page.
            new Page().Text(70, 100, "bold").Text(70.3, 100, "bold").Text(200, 100, "once"),
            new Page().Raw("BT /F1 10 Tf 0 1 -1 0 100 642 Tm (goes up) Tj ET").Text(200, 180, "beside it"),
        ];
    }

    // --- The files --------------------------------------------------------------------------------------------------

    static byte[] Write(IReadOnlyList<Page> pages)
    {
        const string font = "<< /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> >>";
        var objects = new List<string>
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            $"<< /Type /Pages /Kids [{string.Join(' ', pages.Select((_, i) => $"{4 + 2 * i} 0 R"))}] /Count {pages.Count} >>",
        };
        foreach (var page in pages)
        {
            var content = page.Content;
            objects.Add($"<< /Length {content.Length} >>\nstream\n{content}\nendstream");
            objects.Add($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font {font} >> /Contents {objects.Count} 0 R >>");
        }
        var file = new StringBuilder("%PDF-1.7\n");
        var places = new List<int>();
        foreach (var (i, text) in objects.Index())
        {
            places.Add(file.Length);
            file.Append(CultureInfo.InvariantCulture, $"{i + 1} 0 obj\n{text}\nendobj\n");
        }
        var table = file.Length;
        file.Append(CultureInfo.InvariantCulture, $"xref\n0 {objects.Count + 1}\n0000000000 65535 f \n");
        foreach (var place in places)
            file.Append(CultureInfo.InvariantCulture, $"{place:0000000000} 00000 n \n");
        file.Append(CultureInfo.InvariantCulture, $"trailer\n<< /Size {objects.Count + 1} /Root 1 0 R >>\nstartxref\n{table}\n%%EOF\n");
        return Encoding.Latin1.GetBytes(file.ToString());
    }

    /// <summary>What a page shows. Places are counted from the left and from the top, those of texts to the line their letters stand on.</summary>
    sealed class Page
    {
        const int Height = 842;

        // The widths of Helvetica's letters from the space to "~", by the thousandth of their size.
        static readonly int[] Widths = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015,
            667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333,
            556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584];

        readonly StringBuilder content = new();

        public string Content => content.ToString().TrimEnd('\n');

        /// <summary>The lines the first and the last row of texts stand on.</summary>
        public double First { get; private set; }
        public double Last { get; private set; }

        public static double Width(string text, double size) => text.Sum(c => Widths[c - ' ']) * size / 1000;

        public Page Raw(string operators)
        {
            content.Append(operators).Append('\n');
            return this;
        }

        static string Said(double number) => number.ToString("0.###", CultureInfo.InvariantCulture);

        public Page Text(double x, double y, string text, double size = 10, bool isRight = false)
            => Raw($"BT /F1 {Said(size)} Tf {Said(isRight ? x - Width(text, size) : x)} {Said(Height - y)} Td ({text}) Tj ET");

        public Page Lines(double x, double y, string[] texts, double pitch)
        {
            for (var i = 0; i < texts.Length; i++)
                Text(x, y + pitch * i, texts[i]);
            return this;
        }

        public Page Rows(double[] places, double y, string[][] rows, double pitch = 16)
        {
            (First, Last) = (y, y + pitch * (rows.Length - 1));
            for (var r = 0; r < rows.Length; r++)
            {
                for (var c = 0; c < rows[r].Length; c++)
                {
                    if (rows[r][c].Length > 0)
                        Text(places[c], y + pitch * r, rows[r][c]);
                }
            }
            return this;
        }

        public Page Line(double x0, double y0, double x1, double y1) => Raw($"0.5 w {Said(x0)} {Said(Height - y0)} m {Said(x1)} {Said(Height - y1)} l S");

        public Page Frame(double[] across, double[] down)
        {
            foreach (var y in down)
                Line(across[0], y, across[^1], y);
            foreach (var x in across)
                Line(x, down[0], x, down[^1]);
            return this;
        }

        /// <summary>A box without a line round it, behind what comes after it.</summary>
        public Page Box(double x, double y, double width, double height, double grey)
            => Raw($"{Said(grey)} g {Said(x)} {Said(Height - y - height)} {Said(width)} {Said(height)} re f 0 g");

        /// <summary>A picture of two by two points of colour.</summary>
        public Page Picture(double x, double y, double width, double height)
            => Raw($"q {Said(width)} 0 0 {Said(height)} {Said(x)} {Said(Height - y - height)} cm BI /W 2 /H 2 /CS /G /BPC 8 /F /AHx ID 00FF7F40> EI Q");
    }
}
