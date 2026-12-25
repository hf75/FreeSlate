using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

// Where the objects of cells and those of drawings meet: boxes of notes as shapes, groups in pivot tables, copied objects, tables of queries, slicers of tables. And that each run is one step,
// whatever it made: the parts of the workbook are the same after an undo as before the run, and after a redo as after it.
public sealed partial class DrawnSteps
{
    /// <summary>
    /// The parts of the file a workbook is written as, each as text. Without the lists of texts and formats, which only grow, what names them, the properties that tell when, the number of the last
    /// calculation, and what the windows show: a step done again shows the place where it was made.
    /// </summary>
    static Dictionary<string, string> Parts(Workbook book)
    {
        using var zip = new ZipArchive(new MemoryStream(book.ToArray()));
        var parts = zip.Entries.Where(e => e.FullName is not ("[Content_Types].xml" or "xl/_rels/workbook.xml.rels" or "xl/sharedStrings.xml" or "xl/styles.xml" or "xl/model/item.data") && !e.FullName.StartsWith("docProps", StringComparison.Ordinal))
            .ToDictionary(e => e.FullName, e =>
            {
                using var reader = new StreamReader(e.Open(), System.Text.Encoding.Latin1);
                return Views().Replace(reader.ReadToEnd(), "");
            });
        // The data model is written with new numbers of its own each time: what it holds.
        if (book.Model is { } model)
        {
            parts["the data model"] = string.Join("; ", model.Tables.Select(t => $"{t.Name} {t.Rows}: {string.Join(", ", t.Columns.Select(c => c.Name))}; {string.Join(", ", t.Measures.Select(m => $"{m.Name}={m.Formula}"))}"))
                + "; " + string.Join(", ", model.Relationships.Select(r => r.ToString()));
        }
        return parts;
    }

    [GeneratedRegex("<sheetViews.*?</sheetViews>|<(workbookView|calcPr)\\b[^>]*>", RegexOptions.Singleline)]
    private static partial Regex Views();

    static string Others(Dictionary<string, string> one, Dictionary<string, string> other) =>
        string.Join(", ", one.Keys.Union(other.Keys).Where(k => one.GetValueOrDefault(k) != other.GetValueOrDefault(k)).Order(StringComparer.Ordinal));

    /// <summary>A run is a step of its own: undone and done again as a whole.</summary>
    void OneStep(string name, string body, string filled = "")
    {
        var at = new MacroWorkbook([("Module1", Data + "Sub Before()\r\n" + filled + "\r\nEnd Sub\r\nFunction One() As String\r\n" + body + "\r\nEnd Function\r\n")], new DateTime(2026, 1, 15, 9, 0, 0));
        at.Run("Before");
        var before = Parts(at.Book);
        at.Book.History.Begin();
        try
        {
            at.Run("One");
        }
        catch (Exception e)
        {
            Is(name + ": the macro runs", "", e.Message);
            return;
        }
        var after = Parts(at.Book);
        Is(name + ": it changes something", true, Others(before, after).Length > 0);
        Is(name + ": undone", true, at.Book.History.Undo());
        Is(name + ": nothing of it is left", "", Others(before, Parts(at.Book)));
        Is(name + ": it was one step", false, at.Book.History.CanUndo);
        Is(name + ": done again", true, at.Book.History.Redo());
        Is(name + ": all of it is there again", "", Others(after, Parts(at.Book)));
    }

    partial void Joined()
    {
        var (told, at) = Ran("""
                Dim c As Comment, s As Shape
                Set c = ActiveSheet.Range("B3").AddComment("first")
                Set s = c.Shape
                s.Left = 150: s.Top = 60: s.Width = 200: s.Height = 80
                s.Fill.ForeColor.RGB = RGB(200, 220, 240): s.Line.Weight = 2: s.Name = "Mine"
                s.TextFrame.HorizontalAlignment = xlCenter: s.TextFrame.Characters(1, 2).Font.Bold = True
                ActiveSheet.Shapes.AddShape 1, 300, 10, 50, 20
                One = Told(TypeName(s), s.Type, s.Width, ActiveSheet.Shapes.Count, ActiveSheet.Shapes(2).Name, ActiveSheet.Shapes("Mine").Left, ActiveSheet.DrawingObjects.Count)
            """);
        Is("the box of a note is a shape", "Shape|4|200,25|2|Mine|150|1", told);
        var box = Saved(at.Book).NoteBox("B3")!;
        Is("its box in the file", ("Mine", 150.0, 60.0, 200.25, 80.25, "#c8dcf0", 2.0, "Center"),
            (box.Name, box.Left, box.Top, box.Width, box.Height, box.Fill?.ToHex()[..7], box.LineWidth, box.HorizontalAlignment.ToString()));
        Is("its text there", "first", Saved(at.Book).Notes[0].Text);

        (told, at) = Ran("""
                Dim s As Shape
                Set s = ActiveSheet.Shapes.AddShape(1, 100, 20, 60, 30)
                s.Fill.ForeColor.RGB = 255
                s.Copy
                ActiveSheet.Range("D10").Select: ActiveSheet.Paste
                One = Told(ActiveSheet.Shapes.Count, Selection.Left, Selection.Top, ActiveSheet.Shapes(2).Fill.ForeColor.RGB)
                ActiveSheet.Shapes(1).Cut
                ActiveSheet.Paste ActiveSheet.Range("H3")
                One = One & "|" & Told(ActiveSheet.Shapes.Count, ActiveSheet.Shapes(2).Left, ActiveSheet.Shapes(2).Top)
                ActiveSheet.Range("A1:B2").Value = 5
                ActiveSheet.Range("A1:B2").CopyPicture
                ActiveSheet.Range("A20").Select: ActiveSheet.Paste
                One = One & "|" & Told(ActiveSheet.Shapes.Count, ActiveSheet.Shapes(3).Type, ActiveSheet.Shapes(3).Width)
                ActiveSheet.Range("A1:B2").Copy
                ActiveSheet.Pictures.Paste(Link:=True).Name = "Seen"
                One = One & "|" & Told(ActiveSheet.Pictures.Count, ActiveSheet.Pictures("Seen").Formula)
            """);
        Is("objects through the clipboard", "2|180|135|255|2|420|30|3|13|120|2|Sheet1!$A$1:$B$2 ", told);
        Is("what was pasted, in the file", "Shape, Shape, Picture, Picture", string.Join(", ", Saved(at.Book).Drawings.Select(d => d.Kind)));

        (told, at) = Ran(Table + """
                pt.PivotFields("Region").Orientation = xlHidden
                pt.PivotFields("Units").Orientation = xlRowField
                pt.PivotFields("Units").DataRange.Cells(1).Group Start:=1, End:=13, By:=4
                One = Told(pt.PivotFields("Units").PivotItems.Count, pt.RowRange.Cells(2, 1).Text, pt.RowRange.Cells(3, 1).PivotItem.Name, pt.RowRange.Cells(2, 1).PivotCell.PivotCellType)
                pt.RowRange.Cells(2, 1).Ungroup
                One = One & "|" & pt.RowRange.Cells.Count & "|" & ActiveSheet.Range("G4").PivotTable.Name & "|" & ActiveSheet.Range("G4").PivotField.Name
                pt.RowRange.Cells(2, 1).Resize(3).Group
                One = One & "|" & pt.RowFields.Count & "|" & pt.RowRange.Cells(2, 1).Text
            """);
        Is("groups of numbers and by hand", "5|1-4|5-8|1|14|Sales|Units|2|Gruppe1", told);
        Is("the groups in the file", 2, Saved(at.Book).PivotTables[0].RowFields.Count);

        (told, at) = Ran(""""""
                Dim t As ListObject
                ActiveWorkbook.Queries.Add "Numbers", "let Source = #table({""A"", ""B""}, {{1, ""x""}, {2, ""y""}}) in Source"
                With ActiveSheet.ListObjects.Add(SourceType:=0, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Numbers;Extended Properties=""""", Destination:=Range("$B$2")).QueryTable
                    .CommandType = xlCmdSql
                    .CommandText = Array("SELECT * FROM [Numbers]")
                    .ListObject.DisplayName = "Numbers_2"
                    .Refresh BackgroundQuery:=False
                End With
                Set t = ActiveSheet.ListObjects("Numbers_2")
                One = Told(t.Range.Address, t.SourceType, t.QueryTable.QueryType, Range("C4").Value, ActiveSheet.QueryTables.Count)
            """""");
        Is("a table of a query as it is recorded", "$B$2:$C$4|3|5|y|0", told);
        Is("in its file", "Numbers_2 B2:C4", string.Join("; ", Saved(at.Book).Workbook.Tables.Select(t => $"{t.Name} {t.Range}")));

        (told, at) = Ran("""
                Dim lo As ListObject
                Fill
                Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:D13"), , xlYes): lo.Name = "Sales"
                ActiveWorkbook.SlicerCaches.Add2(lo, "Region").Slicers.Add ActiveSheet, , "Regions"
                lo.Slicers(1).SlicerCache.SlicerItems("West").Selected = False
                One = Told(lo.Slicers.Count, lo.Slicers("Regions").Caption, Range("A1:A13").SpecialCells(xlCellTypeVisible).Count)
            """);
        Is("a slicer of a table", "1|Region|9", told);
        Is("the slicer in the file", 1, Saved(at.Book).Slicers.Count);

        OneStep("shapes", """
                Dim s As Shape
                Set s = ActiveSheet.Shapes.AddShape(1, 10, 10, 90, 40): s.TextFrame2.TextRange.Text = "words": s.Fill.ForeColor.RGB = 255
                ActiveSheet.Shapes.AddTextbox(1, 10, 60, 90, 40).Copy: ActiveSheet.Paste
                ActiveSheet.Hyperlinks.Add s, "https://example.com/"
            """);
        OneStep("notes", """
                With ActiveSheet.Range("B3").AddComment("first").Shape
                    .Left = 150: .Fill.ForeColor.RGB = 255: .TextFrame.Characters(1, 2).Font.Bold = True
                End With
            """);
        OneStep("a chart", """
                ActiveSheet.Shapes.AddChart2(201, xlColumnClustered, 120, 10, 300, 200).Select
                ActiveChart.SetSourceData Source:=ActiveSheet.Range("A1:B3")
                ActiveChart.ChartTitle.Text = "Stock"
                ActiveSheet.Shapes.AddShape(msoShapeRectangle, 120, 220, 300, 30).TextFrame2.TextRange.Text = "Counted today"
            """, "    Fill");
        OneStep("a chart's sheet", """
                Charts.Add
                ActiveChart.SetSourceData Sheets("Sheet1").Range("A1:B5")
            """, "    Fill");
        OneStep("a pivot table with a slicer", Table.Replace("    Fill\n", "", StringComparison.Ordinal).Replace("    Fill\r\n", "", StringComparison.Ordinal) + """
                ActiveWorkbook.SlicerCaches.Add2(pt, "Region").Slicers.Add ActiveSheet, , "Regions", "Region", 10, 400, 144, 120
                ActiveWorkbook.SlicerCaches(1).SlicerItems("West").Selected = False
                pt.PivotFields("Units").Orientation = xlColumnField
                pt.PivotFields("Units").DataRange.Cells(1).Group
            """, "    Fill");
        OneStep("a query with its table", """
                ActiveWorkbook.Queries.Add "Numbers", "let Source = #table({""A"", ""B""}, {{1, ""x""}, {2, ""y""}}) in Source"
                With ActiveSheet.ListObjects.Add(SourceType:=0, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Numbers", Destination:=Range("$B$2")).QueryTable
                    .CommandText = Array("SELECT * FROM [Numbers]")
                    .Refresh BackgroundQuery:=False
                End With
            """);
        OneStep("cells and what lies over them", """
                Range("A1").Value = 1: Range("A2").Formula = "=A1+1"
                ActiveSheet.Shapes.AddShape 9, 10, 10, 90, 40
                Range("A2").Interior.Color = 255
                Worksheets.Add
                ActiveSheet.Shapes.AddShape 9, 10, 10, 90, 40
            """);
    }
}
