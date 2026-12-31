using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Tables: their rows, columns and cells, their lines and styles.
public sealed partial class SlideSteps
{
    /// <summary>A table's texts, its rows on lines of their own, places a merged cell covers left empty; the widths and heights before them.</summary>
    static string Shown(SlideTable table)
    {
        var said = $"{string.Join(' ', table.ColumnWidths.Select(N))} | {string.Join(' ', table.RowHeights.Select(N))}";
        for (var r = 0; r < table.Rows; r++)
        {
            said += " / " + string.Join(", ", Enumerable.Range(0, table.Columns).Select(c => table[r, c] is var cell && (cell.Row, cell.Column) == (r, c)
                ? cell.Text.Replace('\n', '+') + (cell.Span != (1, 1) ? $"({cell.Span.Rows}x{cell.Span.Columns})" : "") : "."));
        }
        return said;
    }

    /// <summary>Has every cell say where it stands: "b3" is the second row's third.</summary>
    static void Lettered(PresentationDocument deck, SlideTable table) => deck.Together(() =>
    {
        foreach (var cell in table.Cells)
            cell.Text = $"{(char)('a' + cell.Row)}{cell.Column + 1}";
    });

    void Tables()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideTable Its(PresentationDocument d, int number, int index = 0) => d.Objects(d.Slides[number])[index].Table ?? throw new InvalidOperationException("It is no table.");
        string Plain(PresentationDocument d, int number, int index = 0) => Shown(Its(d, number, index));

        // As PowerPoint makes one where nothing is said of its place: two thirds of the slide.
        Does("a table", deck, () => deck.AddTable(slide, 3, 4), d => Told(d.Objects(d.Slides[1])[0]) + " " + Plain(d, 1), "Table 'Table 1' 160,56.67 640x87.6 160 160 160 160 | 29.2 29.2 29.2 / , , ,  / , , ,  / , , , ");
        Is("its style", "Medium Style 2 - Accent 1 True True False", Its(deck, 1) is var made ? $"{made.Style.Name} {made.HeaderRow} {made.BandedRows} {made.FirstColumn}" : "");
        Asks("Slides[2].Shapes[1].Type", 19);
        Asks("Slides[2].Shapes[1].Table.Rows.Count", 3);
        Asks("Slides[2].Shapes[1].Table.Columns.Count", 4);
        Asks("Slides[2].Shapes[1].Width", 640);
        Asks("Slides[2].Shapes[1].Height", 87.6);
        Asks("Slides[2].Shapes[1].Table.Style.Id", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
        Is("one too low for its text", "20,300 200x57.6", Place(deck.AddTable(slide, 2, 2, 20, 300, 200, 30)));
        Asks("Slides[2].Shapes[2].Height", 57.6);
        Refused<ArgumentOutOfRangeException>("a table of 76 rows", () => deck.AddTable(slide, 76, 2));

        // Rows and columns come and go as in PowerPoint.
        slide = deck.AddSlide(2, deck.Layouts[6].Part);
        var table = deck.AddTable(slide, 3, 3, 20, 20, 300, 90).Table!;
        Lettered(deck, table);
        deck.Together(() =>
        {
            table.SetColumnWidth(1, 60);
            table.SetRowHeight(1, 50);
            table[1, 1].Fill = StyleColor.FromRgb(0xFF0000);
            table[1, 1].Format(new TextFormatting { Bold = true });
            table[1, 1].Margins = (20, 3.6, 7.2, 3.6);
        });
        Is("a table to begin with", "100 60 100 | 30 50 30 / a1, a2, a3 / b1, b2, b3 / c1, c2, c3", Plain(deck, 2));
        Does("a row before the second", deck, () => Its(deck, 2).AddRows(1), d => $"{Plain(d, 2)} {Its(d, 2)[1, 1].Fill?.Argb:X} {N(Its(d, 2)[1, 1].Margins.Left)}", "100 60 100 | 30 50 50 30 / a1, a2, a3 / , ,  / b1, b2, b3 / c1, c2, c3 FFFF0000 20");
        Does("two at the end", deck, () => Its(deck, 2).AddRows(4, 2), d => Plain(d, 2), "100 60 100 | 30 50 50 30 30 30 / a1, a2, a3 / , ,  / b1, b2, b3 / c1, c2, c3 / , ,  / , , ");
        Does("a column before the second", deck, () => Its(deck, 2).AddColumns(1), d => Plain(d, 2), "81.25 48.75 48.75 81.25 | 30 50 50 30 30 30 / a1, , a2, a3 / , , ,  / b1, , b2, b3 / c1, , c2, c3 / , , ,  / , , , ");
        Does("a column at the end", deck, () => Its(deck, 2).AddColumns(4), d => Plain(d, 2), "61.9 37.14 37.14 61.9 61.9 | 30 50 50.4 30 30 30 / a1, , a2, a3,  / , , , ,  / b1, , b2, b3,  / c1, , c2, c3,  / , , , ,  / , , , , ");
        Does("the third row taken away", deck, () => Its(deck, 2).RemoveRows(2), d => Plain(d, 2), "61.9 37.14 37.14 61.9 61.9 | 30 50 30 30 30 / a1, , a2, a3,  / , , , ,  / c1, , c2, c3,  / , , , ,  / , , , , ");
        Does("two columns taken away", deck, () => Its(deck, 2).RemoveColumns(1, 2), d => Plain(d, 2), "61.9 61.9 61.9 | 30 50 30 30 30 / a1, a3,  / , ,  / c1, c3,  / , ,  / , , ");
        Does("the first row moved behind the third", deck, () => Its(deck, 2).MoveRows(0, 1, 3), d => Plain(d, 2), "61.9 61.9 61.9 | 50 30 30 30 30 / , ,  / c1, c3,  / a1, a3,  / , ,  / , , ");
        Does("the last column moved to the front", deck, () => Its(deck, 2).MoveColumns(2, 1, 0), d => Plain(d, 2), "61.9 61.9 61.9 | 50 30 30 30 30 / , ,  / , c1, c3 / , a1, a3 / , ,  / , , ");
        Asks("Slides[3].Shapes[1].Table.Rows.Count", 5);
        Asks("Slides[3].Shapes[1].Table.Rows[1].Height", 50);
        Asks("Slides[3].Shapes[1].Table.Columns[2].Width", 61.905);
        Asks("Slides[3].Shapes[1].Table.Cell(3, 3).Shape.TextFrame.TextRange.Text", "a3");
        Refused<InvalidOperationException>("all rows taken away", () => table.RemoveRows(0, 5));

        // Merged cells.
        slide = deck.AddSlide(3, deck.Layouts[6].Part);
        table = deck.AddTable(slide, 4, 4, 20, 20, 400, 160).Table!;
        Lettered(deck, table);
        Does("four cells merged", deck, () => Its(deck, 3).Merge(0, 0, 2, 2), d => Plain(d, 3), "100 100 100 100 | 40 53.6 40 40 / a1+a2+b1+b2(2x2), ., a3, a4 / ., ., b3, b4 / c1, c2, c3, c4 / d1, d2, d3, d4");
        Refused<InvalidOperationException>("cells merged over a part of a merged one", () => table.Merge(1, 1, 2, 2));
        Does("a row within the merged cell", deck, () => Its(deck, 3).AddRows(1), d => Plain(d, 3), "100 100 100 100 | 40 53.6 53.6 40 40 / a1+a2+b1+b2(3x2), ., a3, a4 / ., ., ,  / ., ., b3, b4 / c1, c2, c3, c4 / d1, d2, d3, d4");
        Does("a column within it", deck, () => Its(deck, 3).AddColumns(1), d => Plain(d, 3),
            "80 80 80 80 80 | 40 53.6 53.6 40 40 / a1+a2+b1+b2(3x3), ., ., a3, a4 / ., ., ., ,  / ., ., ., b3, b4 / c1, , c2, c3, c4 / d1, , d2, d3, d4");
        Does("its first row taken away", deck, () => Its(deck, 3).RemoveRows(0), d => Plain(d, 3), "80 80 80 80 80 | 53.6 53.6 40 40 / (2x3), ., ., ,  / ., ., ., b3, b4 / c1, , c2, c3, c4 / d1, , d2, d3, d4");
        Asks("Slides[4].Shapes[1].Table.Rows.Count", 4);
        Asks("Slides[4].Shapes[1].Table.Cell(1, 1).Shape.Width", 240);
        Asks("Slides[4].Shapes[1].Table.Cell(2, 3).Shape.Height", 107.2);
        Asks("Slides[4].Shapes[1].Table.Cell(3, 1).Shape.Width", 80);
        Refused<InvalidOperationException>("one row of a merged cell moved", () => table.MoveRows(0, 1, 3));

        // Splitting: the cells of the other rows and columns reach over the new lines.
        slide = deck.AddSlide(4, deck.Layouts[6].Part);
        foreach (var (left, top) in new[] { (20.0, 20.0), (350, 20), (20, 220), (350, 220) })
            Lettered(deck, deck.AddTable(slide, 3, 3, left, top, 300, 120).Table!);
        Does("a cell split in two beside each other", deck, () => Its(deck, 4).Split(1, 1, 1, 2), d => Plain(d, 4), "100 50 50 100 | 40 40 40 / a1, a2(1x2), ., a3 / b1, b2, , b3 / c1, c2(1x2), ., c3");
        Does("a cell split in two beneath each other", deck, () => Its(deck, 4, 1).Split(1, 1, 2, 1), d => Plain(d, 4, 1), "100 100 100 | 40 28.8 28.8 40 / a1, a2, a3 / b1(2x1), b2, b3(2x1) / ., , . / c1, c2, c3");
        Does("a merged cell split in three", deck, () =>
        {
            deck.Together(() =>
            {
                Its(deck, 4, 2).Merge(0, 0, 1, 2);
                Its(deck, 4, 2).Split(0, 0, 1, 3);
            });
        }, d => Plain(d, 4, 2), "66.67 33.33 33.33 66.67 100 | 50.4 40 40 / a1+a2, (1x2), ., , a3 / b1(1x2), ., b2(1x2), ., b3 / c1(1x2), ., c2(1x2), ., c3");
        Does("two columns merged in all rows are one", deck, () => deck.Together(() =>
        {
            for (var r = 0; r < 3; r++)
                Its(deck, 4, 3).Merge(r, 0, 1, 2);
        }), d => Plain(d, 4, 3), "200 100 | 50.4 50.4 50.4 / a1+a2, a3 / b1+b2, b3 / c1+c2, c3");
        Asks("Slides[5].Shapes[1].Table.Columns.Count", 4);
        Asks("Slides[5].Shapes[2].Table.Rows.Count", 4);
        Asks("Slides[5].Shapes[2].Height", 137.6);
        Asks("Slides[5].Shapes[3].Table.Columns.Count", 5);
        Asks("Slides[5].Shapes[3].Table.Rows[1].Height", 50.4);
        Asks("Slides[5].Shapes[4].Table.Columns.Count", 2);
        Asks("Slides[5].Shapes[4].Table.Columns[1].Width", 200);

        // Looks of cells, lines, the sizes of the whole.
        slide = deck.AddSlide(5, deck.Layouts[6].Part);
        table = deck.AddTable(slide, 4, 3, 40, 30, 420, 160).Table!;
        Lettered(deck, table);
        Does("lines around four cells", deck, () => Its(deck, 5).SetLines(1, 1, 2, 2, CellLines.Outside, new TableLine(3, StyleColor.FromRgb(0xFF0000))),
            d => string.Join(' ', Its(d, 5).Cells.Select(c => $"{c.LeftLine?.Width}{c.TopLine?.Width}{c.RightLine?.Width}{c.BottomLine?.Width}")), " 3 3 3 33 33 3 33 33  3 3");
        Does("dashes between them", deck, () => Its(deck, 5).SetLines(1, 1, 2, 2, CellLines.Inside, new TableLine(1.5, StyleColor.FromTheme(5), LineDash.Dash)),
            d => $"{Its(d, 5)[1, 1].RightLine} {Its(d, 5)[1, 2].LeftLine == Its(d, 5)[1, 1].RightLine}".Replace("StyleColor ", "", StringComparison.Ordinal).Contains("Dash = Dash", StringComparison.Ordinal) ? "dashed" : "", "dashed");
        Does("no lines around a cell", deck, () => Its(deck, 5)[3, 0].SetLines(CellLines.Outside, TableLine.None), d => $"{Its(d, 5)[3, 0].LeftLine == TableLine.None} {Its(d, 5)[2, 0].BottomLine == TableLine.None}", "True True");
        Does("cells filled", deck, () => deck.Together(() =>
        {
            var t = Its(deck, 5);
            t[1, 0].Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromRgb(0xFFFFFF)), new GradientStop(1, StyleColor.FromTheme(8))] };
            t[2, 0].Pattern = new PatternFill(ShapePattern.DiagonalUp, StyleColor.FromTheme(6), StyleColor.FromRgb(0xFFFFFF));
            t[1, 1].SetPicture(Small);
            t[3, 1].Fill = StyleColor.FromTheme(7);
            t[3, 1].Transparency = 0.5;
            t[3, 2].Filled = false;
            t[0, 2].FallingLine = new TableLine(2);
        }), d => Its(d, 5) is var t ? $"{t[1, 0].Gradient?.Stops.Count} {t[2, 0].Pattern?.Pattern} {t[1, 1].Picture?.Length == Small.Length} {N(t[3, 1].Transparency)} {t[3, 2].Filled} {t[0, 2].FallingLine?.Width}" : "", "2 DiagonalUp True 0.5 False 2");
        Does("where the text stands", deck, () => deck.Together(() =>
        {
            var t = Its(deck, 5);
            t[2, 1].Anchor = TextAnchor.Middle;
            t[2, 2].Anchor = TextAnchor.Bottom;
            t[3, 1].Way = TextWay.Down;
            t[2, 1].Format(new ParagraphFormatting { Alignment = "right" });
            t[2, 2].Format(new TextFormatting { Size = 12, Italic = true, Color = "0000FF" });
        }), d => Its(d, 5) is var t ? $"{t[2, 1].Anchor} {t[2, 2].Anchor} {t[3, 1].Way} {Plain(d, 5)}" : "", "Middle Bottom Down 140 140 140 | 40 40 40 40 / a1, a2, a3 / b1, b2, b3 / c1, c2, c3 / d1, d2, d3");
        Asks("Slides[6].Shapes[1].Table.Cell(2, 2).Borders[2].Weight", 3);
        Asks("Slides[6].Shapes[1].Table.Cell(2, 2).Borders[4].DashStyle", 4);
        Asks("Slides[6].Shapes[1].Table.Cell(2, 2).Shape.Fill.Type", 6);
        Asks("Slides[6].Shapes[1].Table.Cell(2, 1).Shape.Fill.Type", 3);
        Asks("Slides[6].Shapes[1].Table.Cell(3, 1).Shape.Fill.Type", 2);
        Asks("Slides[6].Shapes[1].Table.Cell(3, 2).Shape.TextFrame.VerticalAnchor", 3);
        Asks("Slides[6].Shapes[1].Table.Cell(4, 2).Shape.TextFrame.Orientation", 3);
        Asks("Slides[6].Shapes[1].Table.Cell(4, 3).Shape.Fill.Visible", 0);

        slide = deck.AddSlide(6, deck.Layouts[6].Part);
        table = deck.AddTable(slide, 3, 3, 20, 20, 300, 120).Table!;
        Lettered(deck, table);
        Does("made wider", deck, () => Its(deck, 6).Shape.Width = 450, d => $"{Place(Its(d, 6).Shape)} {Plain(d, 6)}", "20,20 450x120 150 150 150 | 40 40 40 / a1, a2, a3 / b1, b2, b3 / c1, c2, c3");
        Does("made higher", deck, () => Its(deck, 6).Shape.Height = 240, d => $"{Place(Its(d, 6).Shape)} {string.Join(' ', Its(d, 6).RowHeights.Select(N))}", "20,20 450x240 80 80 80");
        Does("as low as it goes", deck, () => Its(deck, 6).Shape.Height = 30, d => $"{Place(Its(d, 6).Shape)}", "20,20 450x86.4");
        Does("a column of its own width", deck, () => Its(deck, 6).SetColumnWidth(0, 30), d => $"{Place(Its(d, 6).Shape)} {string.Join(' ', Its(d, 6).RowHeights.Select(N))}", "20,20 330x151.2 50.4 50.4 50.4");
        Does("columns alike", deck, () => Its(deck, 6).DistributeColumns(), d => Place(Its(d, 6).Shape), "20,20 330x86.4");
        Asks("Slides[7].Shapes[1].Width", 330);
        Asks("Slides[7].Shapes[1].Height", 86.4);

        // Styles: what the cells say themselves goes, their texts' look stays.
        var styled = deck.AddTable(slide, 4, 4, 400, 20, 400, 160).Table!;
        Lettered(deck, styled);
        styled[1, 1].Fill = StyleColor.FromRgb(0xFFFF00);
        Does("a style of the gallery", deck, () => Its(deck, 6, 1).SetStyle("Dark Style 1 - Accent 2"), d => Its(d, 6, 1) is var t ? $"{t.Style.Name} {t[1, 1].Fill == null} {Entries(d, "ppt/tableStyles").Count()}" : "", "Dark Style 1 - Accent 2 True 1");
        Does("its options", deck, () => deck.Together(() =>
        {
            var t = Its(deck, 6, 1);
            (t.TotalRow, t.LastColumn, t.FirstColumn, t.BandedColumns, t.BandedRows) = (true, true, true, true, false);
        }), d => Its(d, 6, 1) is var t ? $"{t.HeaderRow} {t.TotalRow} {t.FirstColumn} {t.LastColumn} {t.BandedRows} {t.BandedColumns}" : "", "True True True True False True");
        Refused<ArgumentException>("a style there is not", () => styled.SetStyle("Dark Style 9"));
        Is("the gallery", "74 Medium Style 2 - Accent 1", $"{SlideTable.Styles.Count} {SlideTable.Styles[0].Name}");
        Asks("Slides[7].Shapes[2].Table.Style.Id", "{37CE84F3-28C3-443E-9E96-99CF82512B78}");
        Asks("Slides[7].Shapes[2].Table.LastRow", true);
        Asks("Slides[7].Shapes[2].Table.HorizBanding", false);
        Asks("Slides[7].Shapes[2].Table.VertBanding", true);
        var behind = deck.AddTable(slide, 2, 2, 400, 260, 200, 60).Table!;
        Does("a color behind the cells", deck, () => deck.Together(() =>
        {
            var t = Its(deck, 6, 2);
            t.Background = StyleColor.FromRgb(0xFFEE00);
            t[1, 0].Filled = false;
            t.RightToLeft = true;
        }), d => Its(d, 6, 2) is var t ? $"{t.Background?.Argb:X} {t.RightToLeft}" : "", "FFFFEE00 True");
        Asks("Slides[7].Shapes[3].Table.Background.Fill.ForeColor.RGB", 0x00EEFF);
        Asks("Slides[7].Shapes[3].Table.TableDirection", 2);
        Is("a cell of a table that is gone", "The object was deleted.", behind.Shape is var gone && Try(() => { gone.Delete(); _ = behind[0, 0].Text; }) is var told ? told : "");
        deck.Undo();

        // Into a placeholder.
        slide = deck.AddSlide(7, deck.Layouts[1].Part);
        Does("a table in a place for anything", deck, () => deck.Placeholder(deck.Slides[7], PlaceholderKind.Content)!.SetTable(3, 4), d => d.Objects(d.Slides[7])[1] is var o ? $"{Told(o)} {o.Placeholder} {Plain(d, 7, 1)}" : "",
            "Table 'Inhaltsplatzhalter 2' 66,143.75 828x87.6 Content 207 207 207 207 | 29.2 29.2 29.2 / , , ,  / , , ,  / , , , ");
        Asks("Slides[8].Shapes[2].Type", 14);
        Asks("Slides[8].Shapes[2].HasTable", -1);
        Refused<InvalidOperationException>("another one where it stands", () => deck.Objects(deck.Slides[7])[1].SetTable(2, 2));
        Keep("tables", deck);

        // Tables PowerPoint made: what is not changed stays as it is in the file.
        using var theirs = PresentationDocument.Open(Corpus("tables"));
        var first = theirs.Slides.SelectMany(s => theirs.Objects(s)).First(o => o.Kind == SlideShapeKind.Table);
        Does("a cell of PowerPoint's table", theirs, () => first.Table![1, 1].Text = "changed", d => d.Shape(first.Slide, first.Id)?.Table?[1, 1].Text ?? "", "changed");
        Does("a row in PowerPoint's table", theirs, () => first.Table!.AddRows(1), d => $"{d.Shape(first.Slide, first.Id)?.Table?.Rows}", $"{first.Table!.Rows + 1}");
        Keep("tables-theirs", theirs);
    }

    static string Try(Action action)
    {
        try
        {
            action();
            return "";
        }
        catch (InvalidOperationException e)
        {
            return e.Message;
        }
    }
}
