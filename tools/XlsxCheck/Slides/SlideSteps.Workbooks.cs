using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Cells and charts of workbooks put on slides.
public sealed partial class SlideSteps
{
    /// <summary>A workbook with a small report: a title over merged cells, a table with borders, fills, formulas, a conditional format, a link, a hidden row and a hidden column, and a chart.</summary>
    static Workbook Report()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        book.RenameSheet(sheet, "Harbour");
        sheet["A1"] = "Ferries in spring";
        sheet.Merge("A1:E1");
        sheet.Format(RangeRef.Parse("A1:E1"), new FormatChange { Bold = true, FontSize = 16, FontColor = StyleColor.FromRgb(0x1F3F60), Horizontal = HorizontalAlignment.Center });
        foreach (var (text, column) in new[] { "Line", "April", "May", "Notes", "Share" }.Select((t, i) => (t, i)))
            sheet[1, column] = text;
        foreach (var (row, line, april, may) in new[] { (2, "North", 1200.5, 1380.0), (3, "South", 860, 905.25), (4, "Hidden", 1, 2), (5, "West", 430, 395) })
        {
            (sheet[row, 0], sheet[row, 1], sheet[row, 2]) = (line, april, may);
            sheet[row, 3] = row == 2 ? "over two\nlines" : row == 3 ? "see web" : "";
            sheet.SetFormula(row, 4, $"C{row + 1}/SUM(C3:C6)");
        }
        sheet.HideRows(4, 4);
        sheet["G1"] = "nothing of the report";
        sheet["H9"] = 4711;
        sheet.Format(RangeRef.Parse("A2:E2"), new FormatChange { Bold = true, FontColor = StyleColor.FromRgb(0xFFFFFF), Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromRgb(0x2A6FB0) } });
        sheet.Format(RangeRef.Parse("B3:C6"), new FormatChange { NumberFormat = "#,##0.00" });
        sheet.Format(RangeRef.Parse("E3:E6"), new FormatChange { NumberFormat = "0%" });
        foreach (var row in new[] { 1, 2, 3, 5 })
            sheet.SetBorder(new RangeRef(row, 0, row, 4), BorderSides.Bottom, row == 5 ? BorderStyle.Double : BorderStyle.Thin, StyleColor.FromRgb(0x808080));
        sheet.Format(RangeRef.Parse("D3:D6"), new FormatChange { WrapText = true, Vertical = VerticalAlignment.Top, Italic = true });
        sheet.Format(RangeRef.Parse("A4"), new FormatChange { Indent = 1 });
        sheet.SetTextRuns("A3", new RichTextRun("No", new CellFont { Bold = true }), new RichTextRun("rth", new CellFont { Color = StyleColor.FromRgb(0xC00000) }));
        sheet.SetHyperlink("D4", "https://example.com/", "see web");
        sheet.SetColumnWidth(0, 0, 14);
        sheet.SetColumnWidth(3, 3, 16);
        book.Recalculate();
        var chart = sheet.AddChart(ChartKind.Column, "A2:C6", 400, 10, 360, 216);
        chart.Title = "Passengers";
        return book;
    }

    void Workbooks()
    {
        using var book = Report();
        var sheet = book.Sheets[0];
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(0, deck.Layouts[6].Part);

        // ---- Cells as a table
        string Cells(PresentationDocument d, string name) => d.Shape(slide, name)?.Table is { } t ? string.Join(" / ", Enumerable.Range(0, t.Rows).Select(r => string.Join(" | ", Enumerable.Range(0, t.Columns).Select(c => t[r, c] is var cell && (cell.Row, cell.Column) == (r, c) ? cell.Text.Replace("\v", "\\v") : "<")))) : "none";
        const string Shown = "Ferries in spring | < | < | < | < / Line | April | May | Notes | Share / North | 1,200.50 | 1,380.00 | over two\\vlines | 51% / South | 860.00 | 905.25 | see web | 34% / West | 430.00 | 395.00 |  | 15%";
        book.Culture = Culture.EnUS;
        SlideShape table = null!;
        Does("cells as a table", deck, () => table = deck.AddTable(slide, sheet, "A1:E6", 40, 40), d => d.Shape(slide, "Table 1") is { } s ? Cells(d, "Table 1") : "none", Shown);
        Is("as wide as the cells", N(Math.Round(Enumerable.Range(0, 5).Sum(c => Math.Truncate(sheet.ColumnWidth(c) * 7 + 5)) * 0.75, 1)), N(Math.Round(table.Width, 1)));
        string Look(int row, int column) => table.Table![row, column] is var cell && deck.FormatAt(cell.Paragraphs[0], 0) is var f && deck.FormatOf(cell.Paragraphs[0]) is var p
            ? $"{f.Font} {N(f.Size ?? 0)}{(f.Bold == true ? " bold" : "")}{(f.Italic == true ? " italic" : "")} {f.Color} {p.Alignment} {(cell.Fill is { } fill ? Color(fill) : "none")} {cell.Anchor} {(cell.BottomLine is { } line ? $"{N(line.Width)} {line.Compound}" : "no line")}" : "";
        var font = sheet.Style(2, 1).Font.Name;
        Is("the title", $"{font} 16 bold 1F3F60 center none Bottom no line", Look(0, 0));
        Is("the head", $"{font} 11 bold FFFFFF left 2A6FB0 Bottom 0.5 Single", Look(1, 1));
        Is("a number", $"{font} 11 000000 right none Bottom 0.5 Single", Look(2, 1));
        Is("a text at the top", $"{font} 11 italic 000000 left none Top 0.5 Single", Look(2, 3));
        Is("the last row", $"{font} 11 000000 right none Bottom 1.5 Double", Look(4, 2));
        Is("letters of several kinds", "True C00000", $"{deck.FormatAt(table.Table![2, 0].Paragraphs[0], 0).Bold} {deck.FormatAt(table.Table![2, 0].Paragraphs[0], 3).Color}");
        Is("a link", "https://example.com/", deck.LinkAt(table.Table![3, 3].Paragraphs[0], 0)?.Target ?? "none");
        SlideShape wide = null!;
        Does("cells as wide as asked", deck, () => wide = deck.AddTable(slide, sheet, RangeRef.Parse("A2:C6"), 40, 260, 600), d => Cells(d, "Table 2"), "Line | April | May / North | 1,200.50 | 1,380.00 / South | 860.00 | 905.25 / West | 430.00 | 395.00");
        Is("letters grow with them", N(Math.Round(11 * 600 / (Enumerable.Range(0, 3).Sum(c => sheet.ColumnWidth(c) * 7 + 5) * 0.75), 1)), N(deck.FormatAt(wide.Table![1, 1].Paragraphs[0], 0).Size ?? 0));
        Refused<ArgumentException>("only hidden cells", () => deck.AddTable(slide, sheet, "A5:E5"));
        // Merged cells take rows and columns with them in which no cell begins any more; one whose first row is hidden still shows its text.
        var merged = book.AddSheet("Merged");
        (merged["A1"], merged["C1"], merged["C2"], merged["A3"], merged["C3"]) = ("one", "c1", "c2", "three", "c3");
        merged.Merge("A1:B2");
        merged.Merge("A3:B3");
        merged.SetHyperlink("C3", "https://example.com/c3", "c3");
        var third = deck.AddSlide(1, deck.Layouts[6].Part);
        string Merged(PresentationDocument d, string name) => d.Shape(third, name)?.Table is { } t
            ? string.Join(" / ", Enumerable.Range(0, t.Rows).Select(r => string.Join(" | ", Enumerable.Range(0, t.Columns).Select(c => t[r, c] is var cell && (cell.Row, cell.Column) == (r, c) ? cell.Text : "<")))) : "none";
        Does("merged cells", deck, () => deck.AddTable(third, merged, "A1:C3", 60, 60, 400), d => Merged(d, "Table 1") + (d.Shape(third, "Table 1")?.Table is { } t ? " " + d.LinkAt(t[2, 1].Paragraphs[0], 0)?.Target : ""), "one | c1 / < | c2 / three | c3 https://example.com/c3");
        merged.HideRows(0, 0);
        Does("a merged cell whose first row is hidden", deck, () => deck.AddTable(third, merged, "A1:C3", 60, 260, 400), d => Merged(d, "Table 2"), "one | c2 / three | c3");
        Asks("Slides[2].Shapes[1].Table.Columns.Count", 2);
        Asks("Slides[2].Shapes[1].Table.Cell(3,2).Shape.TextFrame.TextRange.Text", "c3");
        Asks("Slides[2].Shapes[2].Table.Rows.Count", 2);
        var large = book.AddSheet("Wide");
        large[0, 100] = 1;
        Refused<ArgumentOutOfRangeException>("too many columns", () => deck.AddTable(slide, large, new RangeRef(0, 0, 3, 120)));
        Asks("Slides[1].Shapes[1].Table.Rows.Count", 5);
        Asks("Slides[1].Shapes[1].Table.Cell(3,2).Shape.TextFrame.TextRange.Text", "1,200.50");
        Asks("Slides[1].Shapes[1].Table.Cell(1,3).Shape.TextFrame.TextRange.Text", "Ferries in spring");
        Asks("Slides[1].Shapes[1].Table.Cell(2,2).Shape.Fill.ForeColor.RGB", 0xB06F2A);
        Asks("Slides[1].Shapes[1].Table.Cell(4,4).Shape.TextFrame.TextRange.ActionSettings[1].Hyperlink.Address", "https://example.com/");

        // ---- A chart, with its cells only
        var second = deck.AddSlide(2, deck.Layouts[6].Part);
        var chart = sheet.Charts.First();
        string Charted(PresentationDocument d, string name) => d.Shape(second, name) is { Chart: { } c } s
            ? $"{c.Kind} {c.Title} {N(Math.Round(s.Width))}x{N(Math.Round(s.Height))}: {string.Join("; ", c.Series.Select(v => v.Name))}; {string.Join(", ", c.Sheet.Workbook.Sheets.Select(x => $"{x.Name} {x.UsedRange}"))} {c.Sheet["B3"]} {c.Sheet["H9"]}" : "none";
        Does("a chart", deck, () => deck.AddChart(second, chart, 20, 20), d => Charted(d, "Chart 1"), "Column Passengers 360x216: April; May; Harbour A2:C6 1200.5 ");
        Is("the chart of the workbook is as it was", "1 Harbour A1:H9", $"{sheet.Charts.Count()} {sheet.Name} {sheet.UsedRange}");
        Does("a chart with its whole workbook, as wide as asked", deck, () => deck.AddChart(second, chart, 420, 20, width: 480, wholeWorkbook: true), d => Charted(d, "Chart 2"), "Column Passengers 480x288: April; May; Harbour A1:H9, Merged A1:C3, Wide CW1 1200.5 4711");
        Is("the cells it shows are all that came along", "False True", string.Join(' ', Entries(deck, "ppt/embeddings/").Order(StringComparer.Ordinal).Select(e =>
        {
            using var zip = new ZipArchive(new MemoryStream(Entry(deck.ToArray(), e)));
            return zip.Entries.Where(x => x.FullName.EndsWith(".xml", StringComparison.Ordinal)).Any(x => { using var r = new StreamReader(x.Open(), Encoding.UTF8); return r.ReadToEnd().Contains("nothing of the report", StringComparison.Ordinal); });
        })));
        Does("the chart's numbers are changed", deck, () => deck.Shape(second, "Chart 1")!.ChangeChart(c => c.Sheet["B3"] = 2000), d => Charted(d, "Chart 1"), "Column Passengers 360x216: April; May; Harbour A2:C6 2000 ");
        // A chart whose cells have names, and one of the newer kinds.
        book.Names.Set("Sales", "Harbour!$C$3:$C$6");
        var named = sheet.AddChart(ChartKind.Pie, "A2:B6", 10, 300, 200, 200);
        named.Series[0].Values = "Sales";
        Does("a chart whose numbers have a name", deck, () => deck.AddChart(second, named, 20, 280), d => d.Shape(second, "Chart 3")?.Chart is { } c ? $"{c.Kind} {c.Series[0].Values} {c.Sheet["C3"]} {c.Sheet["C6"]}{c.Sheet["B3"]}" : "none", "Pie Harbour!$C$3:$C$6 1380 395");
        var falls = sheet.AddChart(ChartKind.Waterfall, "A2:B6", 10, 300, 240, 200);
        Does("one of the kinds of 2016", deck, () => deck.AddChart(second, falls, 260, 280), d => d.Shape(second, "Chart 4")?.Chart is { } c ? $"{c.Kind} {c.Sheet["B6"]}" : "none", "Waterfall 430");
        // A chart of a program that is less strict about the order of its pieces, without numbers of its series.
        using var loose = Workbook.Open(Rewritten(book.ToArray(), "xl/charts/chart1.xml", x => Regex.Replace(Regex.Replace(x, "<c:idx [^>]*/>(?=<c:order)", ""), "(<c:plotArea>.*</c:plotArea>)(.*)(<c:dispBlanksAs [^>]*/>)", "$3$1$2", RegexOptions.Singleline)));
        Does("a chart whose pieces stand in another order", deck, () => deck.AddChart(second, loose.Sheets[0].Charts.First(), 480, 320, 200, 150), d => $"{d.Shape(second, "Chart 5")?.Chart?.Series.Count}", "2");
        Is("they stand in their order on the slide", "True", $"{Regex.IsMatch(Encoding.UTF8.GetString(Entry(deck.ToArray(), Entries(deck, "ppt/charts/chart").OrderBy(e => e.Length).ThenBy(e => e, StringComparer.Ordinal).Last(e => e.EndsWith(".xml", StringComparison.Ordinal) && !e.Contains("chartEx", StringComparison.Ordinal)))), "<c:ser><c:idx val=\"0\" ?/><c:order .*</c:plotArea>.*<c:dispBlanksAs", RegexOptions.Singleline)}");
        Asks("Slides[3].Shapes.Count", 5);
        Asks("Slides[3].Shapes[1].HasChart", -1);
        Asks("Slides[3].Shapes[1].Chart.ChartTitle.Text", "Passengers");
        Asks("Slides[3].Shapes[1].Chart.SeriesCollection().Count", 2);
        Asks("Slides[3].Shapes[1].Chart.SeriesCollection(1).Name", "April");
        Keep("workbooks", deck);
    }
}
