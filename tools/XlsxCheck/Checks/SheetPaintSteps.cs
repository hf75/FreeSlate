using System.Globalization;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using CellBorder = FreeSlate.Xlsx.Styles.CellBorder;

namespace XlsxCheck.Checks;

/// <summary>
/// Pages of workbooks where only the colors tell whether they are right: cells drawn as slanted boxes, the lines two cells share, grounds that join,
/// the arrows of the auditing commands. The colors, lines and places wanted here are those of the pages Excel prints of the same workbooks.
/// </summary>
public sealed class SheetPaintSteps : PaintSteps
{
    public override string Name => "sheetpaint";

    public override void Run(string folder)
    {
        Boxes();
        Behind();
        Words();
        Shared();
        Joined();
        Arrows();
        Endless();
        MergedToTheEnd(folder);
    }

    /// <summary>
    /// Of cells merged down to a sheet's last row or right to its last one only the text counts for the pages, and of whole columns these with their first row
    /// (as many pages as Excel says it prints: those of a sheet whose last text stands in the cell named here).
    /// </summary>
    void MergedToTheEnd(string folder)
    {
        foreach (var (merged, text, last) in new[]
        {
            ("B1:B200", null, "B200"), ("B1:B1048576", null, "B1"), ("B2:B1048576", null, "A1"), ("B200:B1048576", "B200", "B200"), ("Z1:AB1048576", null, "AB1"), ("Z200:AB1048576", null, "A1"),
            ("A200:XFD200", null, "A1"), ("Z200:XFD200", "Z200", "Z200"), ("Z200:XFD1048576", null, "A1"), ("A1:XFD1048576", null, "A1"),
        })
        {
            Is($"the pages of a sheet with {merged} merged" + (text == null ? "" : " around a text"), Pages(sheet => sheet[last] = "y"), Pages(sheet =>
            {
                if (text != null)
                    sheet[text] = "y";
                sheet.Merge(merged);
            }));
        }

        int Pages(Action<Worksheet> change)
        {
            using var book = Workbook.Create("S");
            var sheet = book.Sheets[0];
            sheet["A1"] = "x";
            change(sheet);
            var file = Path.Combine(folder, "merged-to-the-end.xlsx");
            book.Save(file);
            return XlsxConverter.ToScenes(file).Count;
        }
    }

    /// <summary>How much of its height a row takes on paper, where the letters of the workbook's font are those of a printer.</summary>
    const double Printed = 58.08 / 60;

    static readonly Dictionary<char, string> Letters = new() { ['w'] = "ffffff", ['k'] = "000000", ['r'] = "ff0000", ['g'] = "00ff00", ['b'] = "0000ff", ['y'] = "ffff00", ['c'] = "00ffff", ['m'] = "ff00ff", ['-'] = Any };

    static StyleColor Color(char letter) => StyleColor.FromRgb(uint.Parse(Letters[letter], NumberStyles.HexNumber, CultureInfo.InvariantCulture));

    /// <summary>A sheet on A4 half an inch from the paper's edges, whose columns are 12 characters wide.</summary>
    static byte[] Book(Action<Worksheet> fill)
    {
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        sheet.PageSetup = sheet.PageSetup with { PaperSize = 9, Margins = new PageMargins(0.5, 0.5, 0.5, 0.5, 0.3, 0.3) };
        sheet.SetColumnWidth(0, 15, 12);
        fill(sheet);
        return book.ToArray(WorkbookFormat.OpenXml);
    }

    static BorderEdge Line(char color = 'k', BorderStyle style = BorderStyle.Thin) => new(style, Color(color));

    /// <summary>The look of a cell: its text's angle (counterclockwise), its ground, lines all around.</summary>
    static FormatChange Look(int angle, char? ground = null, bool lined = false) => new()
    {
        TextRotation = angle, Fill = ground is { } letter ? CellFill.Solid(Color(letter)) : null, FontName = "Arial", FontSize = 11,
        Border = lined ? new CellBorder { Left = Line(), Right = Line(), Top = Line(), Bottom = Line() } : null,
    };

    static void Put(Worksheet sheet, string cell, string? text, FormatChange look)
    {
        if (text != null)
            sheet[cell] = text;
        sheet.Format(cell, look);
    }

    /// <summary>The colors at even steps along the rows of a sheet, near the top of each row and near its bottom, by their letters; a dash where a line runs.</summary>
    void Rows(string what, byte[] file, double[] heights, string letters)
    {
        var (places, top) = (new List<string>(), 12.7);
        foreach (var height in heights)
        {
            var bottom = top + height * Printed / 72 * 25.4;
            foreach (var y in new[] { top + 3.4, bottom - 3 })
                places.AddRange(Enumerable.Range(0, 24).Select(k => string.Create(CultureInfo.InvariantCulture, $"{14.5 + k * 5:0.0},{y:0.0}")));
            top = bottom;
        }
        Shows(what, "xlsx", file, string.Join(' ', places), letters.StartsWith('?') ? letters : string.Join(' ', letters.Where(l => l is not (' ' or '|')).Select(l => Letters[l])));
    }

    /// <summary>Which cells are drawn slanted, and where their boxes lie.</summary>
    void Boxes()
    {
        double[] heights = [60, 60, 60, 60, 60, 60, 60, 60];
        var file = Book(sheet =>
        {
            for (var r = 0; r < heights.Length; r++)
                sheet.SetRowHeight(r, r, heights[r]);
            // A text at 45 degrees with lines; without any; with one its neighbour gives; the other way round.
            Put(sheet, "B1", ".", Look(45, 'r', true));
            Put(sheet, "C1", ".", Look(45, 'b', true));
            Put(sheet, "B2", ".", Look(45, 'r'));
            Put(sheet, "C2", ".", Look(45, 'b'));
            Put(sheet, "B3", ".", Look(45, 'r'));
            Put(sheet, "C3", ".", Look(45, 'b'));
            sheet.Format("A3", new FormatChange { Border = new CellBorder { Right = Line() } });
            Put(sheet, "D4", ".", Look(-45, 'r', true));
            Put(sheet, "E4", ".", Look(-45, 'b', true));
            // Upright, joined, empty, with an empty text of a formula.
            Put(sheet, "B5", ".", Look(90, 'r', true));
            Put(sheet, "C5", ".", Look(0, 'b', true));
            Put(sheet, "B6", ".", Look(45, 'r', true));
            sheet.Format("C6", Look(45, 'r', true));
            sheet.Merge("B6:C6");
            sheet.Format("B7", Look(45, 'r', true));
            sheet.Format("D7", Look(45, 'b', true));
            sheet.SetFormula("D7", "=\"\"");
            Put(sheet, "B8", ".", Look(75, 'r', true));
            Put(sheet, "D8", ".", Look(20, 'b', true));
        });
        Rows("Slanted boxes", file, heights, "wwwwwwwwwrrrrrbbbbbwwwww wwwwwwrrrrrbbbbbwwwwwwww wwwwwwwwwrrrrrbbbbbwwwww wwwwwwrrrrrbbbbbwwwwwwww wwwwwwwwwrrrrrbwwwwwwwww wwwwwwrrrrrbbbbwwwwwwwww wwwwwwwwwwwwrrrrrbbbbbww wwwwwwwwwwwwwwwrrrrrbbbb wwwwwrrrrrbbbbbwwwwwwwww wwwwwrrrrrbbbbbwwwwwwwww wwwwwrrrrrrrrrrwwwwwwwww wwwwwrrrrrrrrrrwwwwwwwww wwwwwrrrrrwwwwwwwwwbbbbb wwwwwrrrrrwwwwwwbbbbbwww wwwwwwrrrrrwwwwwwwwwwwww wwwwwrrrrrwwwwwwwbbbbbww");
    }

    /// <summary>What shows behind slanted boxes, and the lines that go with them.</summary>
    void Behind()
    {
        double[] heights = [60, 60, 60, 60, 60, 30];
        var file = Book(sheet =>
        {
            for (var r = 0; r < heights.Length; r++)
                sheet.SetRowHeight(r, r, heights[r]);
            // The fill of the cell a box leans away from, handed on by filled boxes, not by one without a fill.
            sheet.Format("A1", Look(0, 'y'));
            Put(sheet, "B1", ".", Look(45, 'r', true));
            Put(sheet, "C1", ".", Look(45, 'b', true));
            sheet.Format("D1", Look(0, 'g'));
            sheet.Format("A2", Look(0, 'y'));
            Put(sheet, "B2", ".", Look(45, null, true));
            Put(sheet, "C2", ".", Look(45, 'b', true));
            sheet.Format("B3", Look(0, 'y'));
            Put(sheet, "C3", ".", Look(-45, 'r', true));
            Put(sheet, "D3", ".", Look(-45, 'b', true));
            sheet.Format("E3", Look(0, 'g'));
            Put(sheet, "B4", ".", Look(45, 'r', true));
            Put(sheet, "C4", ".", Look(-45, 'b', true));
            Put(sheet, "B5", ".", Look(-45, 'r', true));
            Put(sheet, "C5", ".", Look(45, 'b', true));
            sheet.Format("B6:C6", Look(0, 'c'));
        });
        Rows("Grounds behind slanted boxes", file, heights, "yyyyyyyyyrrrrrbbbbbgwwww yyyyyyrrrrrbbbbbggggwwww yyyyywwwwwwwwwbbbbbwwwww yyyyywwwwwwbbbbbwwwwwwww wwwwwyyrrrrrbbbbbggggggg wwwwwyyyyyrrrrrbbbbbgggg wwwwwwwbbbbbwwwwwwwwwwww wwwwwwrrrrbbbbbwwwwwwwww wwrrrrrrrrrrrrbbbbbwwwww wwww-rrrrrrbbbbbwwwwwwww wwwwwccccccccccwwwwwwwww wwwwwccccccccccwwwwwwwww");
        // The lines met right below the top of a row, in its middle and right above its bottom.
        var lined = Book(sheet =>
        {
            sheet.SetRowHeight(0, 2, 60);
            Put(sheet, "B1", ".", Look(45, null, true));
            Put(sheet, "C1", ".", Look(45, null, true));
            sheet.Format("D1:G1", Look(0, null, true));
            sheet.Format("A2", Look(0, null, true));
            Put(sheet, "B2", ".", Look(45, null, true));
            sheet.Format("C2:F2", Look(0, null, true));
            sheet.Format("A3:B3", Look(0, null, true));
            Put(sheet, "C3", ".", Look(-45, null, true));
            sheet.Format("D3", Look(0, null, true));
        });
        var top = 12.7;
        var at = 0;
        foreach (var wanted in new[] { "126.6 198.4 270.2 286.7 358.4 430.2 502.0", "100.4 172.2 243.9 286.7 358.4 430.2 502.0", "74.2 92.0 146.0 163.8 217.7 286.7 358.4 430.2 502.0", "0.1 126.6 198.4 214.9 286.7 358.4 430.2", "0.1 100.4 172.2 214.9 286.7 358.4 430.2", "0.1 74.2 92.0 146.0 214.9 286.7 358.4 430.2", "0.1 71.4 87.0 158.7 286.7", "0.1 71.4 113.2 185.0 286.7", "0.1 71.4 139.4 193.7 211.2 286.7" })
        {
            var y = top + at / 3 * 60 * Printed / 72 * 25.4 + new[] { 1, 10.25, 19.5 }[at % 3];
            Crossed($"Lines of slanted boxes {at / 3 + 1} {new[] { "above", "between", "below" }[at % 3]}", "xlsx", lined, string.Create(CultureInfo.InvariantCulture, $"13,{y:0.00} 200,{y:0.00}"), wanted);
            at++;
        }
    }

    /// <summary>Where the words of slanted cells stand.</summary>
    void Words()
    {
        string[] letters = ["B", "C", "D", "E", "F", "G"];
        var file = Book(sheet =>
        {
            sheet.SetRowHeight(0, 9, 60);
            HorizontalAlignment?[] sides = [null, HorizontalAlignment.Left, HorizontalAlignment.Center, HorizontalAlignment.Right];
            for (var r = 0; r < 4; r++)
            {
                var angles = new[] { 45, 45, 75, 20, -45, -30 };
                for (var c = 0; c < 6; c++)
                    Put(sheet, letters[c] + (r + 1), c == 1 ? "Two\nlines" : "Abc", Look(angles[c], null, true) with { Horizontal = sides[r], WrapText = c == 1 ? true : null });
            }
            VerticalAlignment[] heights = [VerticalAlignment.Top, VerticalAlignment.Center, VerticalAlignment.Bottom, VerticalAlignment.Justify];
            for (var r = 0; r < 4; r++)
            {
                Put(sheet, "B" + (r + 5), "Abc", Look(45, null, true) with { Vertical = heights[r] });
                Put(sheet, "D" + (r + 5), "Abc", Look(-45, null, true) with { Vertical = heights[r] });
                Put(sheet, "F" + (r + 5), "One\nmore", Look(-45, null, true) with { Vertical = heights[r], WrapText = true, Horizontal = HorizontalAlignment.Left });
            }
        });
        Stands("Words of slanted cells", "xlsx", file, "Abc@128.1,93.2;Two@199.9,93.2;lines@219.2,93.2;Abc@265.9,93.2;Abc@364.8,93.5;Abc@433.1,79.8;Abc@493.7,83.9;Abc@128.1,151.3;Two@199.9,151.3;lines@219.2,151.3;Abc@265.9,151.3;Abc@364.8,151.6;Abc@384.5,137.9;Abc@453.1,142.0;Abc@152.4,209.4;Two@215.3,208.7;lines@233.9,209.4;Abc@292.8,209.4;Abc@378.7,209.7;Abc@408.7,195.9;Abc@473.4,200.1;Abc@176.7,267.5;Two@230.5,266.1;lines@248.5,267.5;Abc@319.6,267.5;Abc@392.7,267.7;Abc@433.1,254.0;Abc@493.7,258.1;Abc@160.9,292.8;Abc@256.8,279.3;One@374.1,279.5;more@354.7,279.5;Abc@144.6,367.2;Abc@273.1,353.7;One@388.2,351.7;more@368.9,351.7;Abc@128.1,441.7;Abc@289.6,428.3;One@402.4,423.9;more@383.1,423.9;Abc@128.1,499.8;Abc@256.8,453.6;One@374.1,453.7;more@354.7,453.7");
    }

    /// <summary>The line two cells share: the heavier one, of equal ones the darker one, but what a condition says before all of them.</summary>
    void Shared()
    {
        static RangeRef At(int row, int column) => new(row, column, row, column);
        (uint Left, uint Right)[] pairs = [(0xFF0000, 0x0000FF), (0x0000FF, 0xFF0000), (0x00A000, 0x808080), (0xFFFF00, 0x00FFFF), (0xFFFFFF, 0xFFFF00), (0x800000, 0x0000FF), (0x640000, 0x0000C8), (0x000050, 0x001000), (0x500000, 0x002000)];
        var file = Book(sheet =>
        {
            for (var i = 0; i < pairs.Length; i++)
            {
                var (a, b) = (StyleColor.FromRgb(pairs[i].Left), StyleColor.FromRgb(pairs[i].Right));
                sheet.Format(At(2 * i, 0), new FormatChange { Border = new CellBorder { Right = new BorderEdge(BorderStyle.Thick, a) } });
                sheet.Format(At(2 * i, 1), new FormatChange { Border = new CellBorder { Left = new BorderEdge(BorderStyle.Thick, b) } });
                sheet.Format(At(2 * i, 3), new FormatChange { Border = new CellBorder { Bottom = new BorderEdge(BorderStyle.Thick, a) } });
                sheet.Format(At(2 * i + 1, 3), new FormatChange { Border = new CellBorder { Top = new BorderEdge(BorderStyle.Thick, b) } });
            }
            sheet.SetRowHeight(0, 2 * pairs.Length, 20.25);
        });
        Shows("Lines two cells share", "xlsx", file, string.Join(' ', Enumerable.Range(0, pairs.Length).Select(i => Place(1, 2 * i + 0.5))) + " " + string.Join(' ', Enumerable.Range(0, pairs.Length).Select(i => Place(3.5, 2 * i + 1))), "0000ff 0000ff 00a000 00ffff ffff00 0000ff 0000c8 000050 500000 0000ff 0000ff 00a000 00ffff ffff00 0000ff 0000c8 000050 500000");
        var ranked = Book(sheet =>
        {
            sheet.SetRowHeight(0, 8, 20.25);
            var (yellow, blue) = (new BorderEdge(BorderStyle.Thin, Color('y')), new BorderEdge(BorderStyle.Thin, Color('b')));
            sheet["A1"] = 1;
            sheet.Format("A1", new FormatChange { Border = new CellBorder { Right = blue } });
            sheet.Format("B1", new FormatChange { Border = new CellBorder { Left = blue } });
            sheet.AddConditionalFormat("A1", ConditionalRule.Formula("A1=1") with { Look = new FormatChange { Border = new CellBorder { Right = yellow } } });
        });
        Shows("A condition's line goes first", "xlsx", ranked, Place(1.004, 0.5), "ffff00");
    }

    /// <summary>A place in columns and rows of 20.25 points from the first cell, in millimeters.</summary>
    static string Place(double column, double row) => string.Create(CultureInfo.InvariantCulture, $"{12.7 + column * 25.31:0.00},{12.7 + row * 20.25 * Printed / 72 * 25.4:0.00}");

    /// <summary>Neighbouring cells of one color are one area, which leaves no seams between them.</summary>
    void Joined()
    {
        static string Grounds(byte[] file, Func<double, double> across, Func<double, double> down)
        {
            using var book = Workbook.Open(file);
            static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is IHoldsItems held ? All(held.Items) : [item]);
            return string.Join(' ', All(book.Pages()[0].Items).OfType<RectItem>().Where(r => r.Width > 20 && r.Height > 10)
                .Select(r => string.Create(CultureInfo.InvariantCulture, $"{across(r.X):0.#},{down(r.Y):0.#},{across(r.X + r.Width):0.#},{down(r.Y + r.Height):0.#}")));
        }
        static double Down(double y) => (y - 36) / (20.25 * Printed);
        static double Across(double x) => (x - 36) / 71.75;
        foreach (var (what, wanted, fill) in new (string, string, Action<Worksheet>)[]
        {
            ("side by side and below", "0,0,3,3", sheet => sheet.Format("A1:C3", Look(0, 'r'))),
            ("over a hidden column", "0,0,2,1", sheet => { sheet.Format("A1:C1", Look(0, 'r')); sheet.HideColumns(1, 1); }),
            ("of two colors", "0,0,2,2 2,0,4,2", sheet => { sheet.Format("A1:B2", Look(0, 'r')); sheet.Format("C1:D2", Look(0, 'b')); }),
            ("not below a wider row", "0,0,3,1 0,1,2,2", sheet => { sheet.Format("A1:C1", Look(0, 'r')); sheet.Format("A2:B2", Look(0, 'r')); }),
            ("not over joined cells", "0,0,1,1 1,0,3,1 3,0,4,1", sheet => { sheet.Format("A1:D1", Look(0, 'r')); sheet.Merge("B1:C1"); }),
        })
            Is("Grounds " + what, wanted, Grounds(Book(sheet => { sheet.SetRowHeight(0, 5, 20.25); fill(sheet); }), Across, Down));
    }

    /// <summary>The arrows of the auditing commands, which Excel prints, and the circles, which it does not; neither stands in the file.</summary>
    void Arrows()
    {
        const string cells = "D1,D4,A6,E12,C14,I16,H22";
        foreach (var (scale, ways) in new (int, (string What, string Way, string Wanted)[])[]
        {
            (100, [("down the first column", "25,10 25,170", "7.7 17.4 27.0 91.1 111.0 374.8 385.8 413.4"), ("down the second", "50,10 50,170", "7.7 17.4 27.0 98.3 250.5 374.8 391.2 413.4"), ("down the third", "72,10 72,170", "17.4 87.0 307.2 374.8 396.0 413.4"), ("down the fourth", "95,10 95,170", "46.4 191.3 307.2 401.1"), ("down the fifth", "120,10 120,170", "229.4 307.2 406.5"),
                ("over the first row", "10,18.3 190,18.3", "7.7 75.4 92.8 146.9 151.2 240.8 290.1")]),
            (60, [("down the first column at 60 percent", "20,10 20,170", "7.7 13.6 19.3 58.3 70.0 228.8 235.5 252.1"), ("down the third at 60 percent", "48,10 48,170", "13.6 55.7 188.2 228.8 241.6 252.1")]),
        })
        {
            using var book = Workbook.Create("S", "Two");
            var sheet = book.Sheets[0];
            sheet.PageSetup = sheet.PageSetup with { PaperSize = 9, Scale = scale, Margins = new PageMargins(0.5, 0.5, 0.5, 0.5, 0.3, 0.3) };
            sheet.SetColumnWidth(0, 15, 12);
            sheet.SetRowHeight(0, 40, 20);
            (sheet["A1"], sheet["B1"], sheet["B8"], sheet["C16"], sheet["B20"], sheet["B21"], book.Sheets[1]["A1"]) = (1, 2, 50, 1, 3, 4, 5);
            foreach (var (cell, formula) in new[] { ("D1", "SUM(A1:B1)"), ("D4", "D1*2"), ("A6", "D4+B1"), ("D10", "1/0"), ("E12", "D10+1"), ("C14", "Two!A1"), ("I16", "C16+1"), ("H22", "SUM(A20:C21)") })
                sheet.SetFormula(cell, "=" + formula);
            sheet.SetValidation("B8", DataValidation.Whole(ComparisonOperator.Between, 1, 10));
            book.Calculate();
            foreach (var cell in cells.Split(','))
                sheet.ShowPrecedents(cell);
            sheet.CircleInvalid();
            var file = book.ToArray(WorkbookFormat.OpenXml);
            if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 } folder)
                File.WriteAllText(Path.Combine(folder, $"arrows{scale}.txt"), $"{Number + 1}|{Number + ways.Length + (scale == 100 ? 1 : 0)}|{cells}|{scale}");
            var pages = book.Pages("S");
            foreach (var (what, way, wanted) in ways)
            {
                if (!Asked("xlsx", file, "Arrows " + what, "crossed", way, wanted))
                    Crossed("Arrows " + what, pages, way, wanted);
            }
            if (scale == 100 && !Asked("xlsx", file, "Colors of arrows", "colors", "72,16.2 110,82 62,88", "0000ff ffffff ffffff"))
                Colored("Colors of arrows", pages, "72,16.2 110,82 62,88", "0000ff ffffff ffffff");
            Is($"Pages of a sheet with arrows at {scale} percent", scale == 100 ? "2" : "1", $"{pages.Count}");
        }
    }

    /// <summary>A text of thousands of letters flows over many pages: each has its own letters at their places, and none of the others.</summary>
    void Endless()
    {
        foreach (var (what, right) in new[] { ("from left to right", false), ("from right to left", true) })
        {
            using var book = Workbook.Create("S");
            var sheet = book.Sheets[0];
            sheet.View = sheet.View with { RightToLeft = right };
            var text = string.Concat(Enumerable.Range(0, 5000).Select(i => (char)((right ? 0x5D0 : 'A') + i % 23)));
            sheet["A1"] = text;
            sheet.Format("A1", new FormatChange { FontName = "Arial" });
            // The cells below say by their texts which column they stand in.
            for (var column = 0; column < 1000; column++)
                sheet[1, column] = column.ToString(CultureInfo.InvariantCulture);
            var pages = book.Pages("S");
            static IEnumerable<TextItem> Texts(IEnumerable<SceneItem> items) => items.SelectMany(i => i is ClipItem clip ? Texts(clip.Items) : i is TextItem one ? [one] : []);
            var (most, places, wrong, shown) = (0, new Dictionary<int, double>(), 0, 0);
            double? width = null;
            foreach (var page in pages)
            {
                var all = Texts(page.Items).ToList();
                var marks = all.Where(t => char.IsAsciiDigit(t.Text[0])).Select(t => (Column: int.Parse(t.Text, CultureInfo.InvariantCulture), At: t.X)).OrderBy(m => m.Column).ToList();
                if (all.Where(t => !char.IsAsciiDigit(t.Text[0])).ToList() is not [var part] || marks.Count < 2)
                    continue;
                shown++;
                most = Math.Max(most, part.Text.Length);
                // All columns are as many of the printer's pixels wide, 600 of them an inch.
                width ??= Math.Round((marks[^1].At - marks[0].At) / (marks[^1].Column - marks[0].Column) / 0.12) * 0.12;
                // Where a letter stands from the beginning of column A on, and which one it is.
                var begin = marks[0].At - marks[0].Column * width.Value;
                for (var i = 0; i < part.Text.Length; i++)
                {
                    var at = (int)Math.Round((part.X + part.Positions[i] - begin) * 20);
                    var letter = part.Text[i] - (right ? 0x5D0 : 'A');
                    if (Enumerable.Range(at - 2, 5).Any(k => places.TryGetValue(k, out var known) && known != letter))
                        wrong++;
                    places[at] = letter;
                }
            }
            Is($"Letters of a long text {what} on a page", true, shown > 20 && most is > 50 and < 400);
            Is($"Letters of a long text {what} that stand elsewhere than on the page before", 0, wrong);
        }
    }
}
