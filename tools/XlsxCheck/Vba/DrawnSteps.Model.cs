using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

// The data model, its pivot tables and slicers, XML maps, and what a workbook's looks are as a whole: made by macros, in the file, taken back.
public sealed partial class DrawnSteps
{
    /// <summary>A table of sales in the data model, with a measure and a pivot table over it.</summary>
    const string Cube = """
            Dim wb As Workbook, pt As PivotTable
            Set wb = ActiveWorkbook
            Fill
            ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:D13"), , xlYes).Name = "Sales"
            wb.Connections.Add2 "Sales in the model", "", "WORKSHEET;" & wb.FullName, wb.Name & "!Sales", 7, True, False
            wb.Model.ModelMeasures.Add "Total", wb.Model.ModelTables("Sales"), "SUM(Sales[Units])", wb.Model.ModelFormatWholeNumber(True)
            Set pt = wb.PivotCaches.Create(xlExternal, wb.Connections("ThisWorkbookDataModel"), 8).CreatePivotTable(Range("G3"), "Cube", , 8)
            pt.CubeFields("[Sales].[Region]").Orientation = xlRowField
            pt.AddDataField pt.CubeFields("[Measures].[Total]"), "Units in all"

        """;

    /// <summary>A map of a list with rows, whose elements are bound to A1 and to a table from A3.</summary>
    const string Mapped = """"
            Dim m As XmlMap, s As String, lo As ListObject
            s = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema""><xs:element name=""list""><xs:complexType><xs:sequence>" & _
                "<xs:element name=""title"" type=""xs:string""/><xs:element name=""row"" maxOccurs=""unbounded""><xs:complexType><xs:sequence>" & _
                "<xs:element name=""name"" type=""xs:string""/><xs:element name=""value"" type=""xs:double""/></xs:sequence></xs:complexType></xs:element>" & _
                "</xs:sequence></xs:complexType></xs:element></xs:schema>"
            Set m = ActiveWorkbook.XmlMaps.Add(s, "list"): m.Name = "Stock"
            Range("A1").XPath.SetValue m, "/list/title"
            Range("A3").XPath.SetValue m, "/list/row/name", , True
            m.ImportXml "<list><title>Tools</title><row><name>Saw</name><value>2.5</value></row><row><name>Axe</name><value>4</value></row></list>"

        """";

    partial void Modelled()
    {
        var (told, at) = Ran(Cube + """
                One = Told(wb.Model.ModelTables.Count, wb.Model.ModelTables(1).RecordCount, wb.Model.ModelMeasures("Total").Formula, pt.CubeFields.Count, pt.TableRange1.Address, Range("H3").Value, Range("H7").Text)
            """);
        Is("a pivot table over the data model", "1|12|SUM(Sales[Units])|7|$G$3:$H$7|Units in all|90", told);
        var saved = Saved(at.Book);
        Is("the model in the file", ("Sales", "Total=SUM(Sales[Units])", "90"),
            (string.Join(", ", saved.Workbook.Model!.Tables.Select(t => t.Name)), string.Join(", ", saved.Workbook.Model.Tables.SelectMany(t => t.Measures).Select(m => $"{m.Name}={m.Formula}")), saved.Text("H7")));

        (told, at) = Ran(Cube + """
                Dim c As SlicerCache
                Set c = wb.SlicerCaches.Add2(pt, "[Sales].[Region]")
                c.Slicers.Add ActiveSheet, "[Sales].[Region].[Region]", "Regions", "Region", 10, 500, 144, 120
                c.VisibleSlicerItemsList = Array("[Sales].[Region].&[West]")
                One = Told(c.SlicerCacheLevels(1).Name, c.SlicerCacheLevels(1).Count, c.FilterCleared, pt.TableRange1.Address, Range("H5").Text, c.SlicerCacheLevels(1).SlicerItems("[Sales].[Region].&[West]").Selected)
            """);
        Is("a slicer over the model", "[Sales].[Region].[Region]|3|Falsch|$G$3:$H$5|26|Wahr", told.Replace("False", "Falsch", StringComparison.Ordinal).Replace("True", "Wahr", StringComparison.Ordinal));
        Is("what it shows, in the file", "West", string.Join(", ", Saved(at.Book).Workbook.SlicerCaches[0].Items.Where(i => i.Chosen).Select(i => i.Caption)));

        (told, at) = Ran(Cube + """
                pt.ConvertToFormulas True
                One = Told(ActiveSheet.PivotTables.Count, Range("G4").Formula, Left(Range("H4").Formula, 10))
            """);
        Is("a pivot table made formulas", "0|=CUBEMEMBER(\"ThisWorkbookDataModel\",\"[Sales].[Region].&[North]\")|=CUBEVALUE", told);

        (told, at) = Ran(Mapped + """
                One = Told(ActiveWorkbook.XmlMaps.Count, Range("A1").Value, ActiveSheet.ListObjects.Count, Range("A4").Value, Range("A5").Value, Range("A4").XPath.Value, ActiveSheet.XmlDataQuery("/list/row/name").Address)
            """);
        Is("cells bound to XML", "1|Tools|1|Saw|Axe|/list/row/name|$A$4:$A$5", told);
        Is("the map in the file", ("Stock", "Tools", "Axe"), (Saved(at.Book).Workbook.XmlMaps[0].Name, Saved(at.Book).Text("A1"), Saved(at.Book).Text("A5")));

        // Every answer as Excel's, measured with files of its own.
        (told, at) = Ran("""
                Dim b As Workbook, m As XmlMap
                Written "items", "Pens", "Ink"
                Written "other", "Paper", "Ink", "Glue"
                Set b = ActiveWorkbook
                One = b.XmlImport(Environ("TEMP") & "\items.xml", Nothing, True, Range("A1")) & Shown
                With b.Connections(1)
                    One = One & "|" & Told(.Name, .Type, .Description, .RefreshWithRefreshAll)
                End With
                Written "items", "Paper", "Ink", "Glue"
                b.RefreshAll
                One = One & "|" & Shown
                Set m = b.XmlMaps(1)
                m.DataBinding.ClearSettings
                One = One & "|" & Shown
                On Error Resume Next
                m.DataBinding.Refresh
                One = One & "|" & Err.Number
                On Error GoTo 0
                m.DataBinding.LoadSettings Environ("TEMP") & "\other.xml"
                One = One & "|" & Shown & "|" & m.DataBinding.Refresh
                m.Import Environ("TEMP") & "\items.xml", True
                One = One & "|" & Shown
                m.ImportXml "<shop><item><what>Text</what></item></shop>", True
                One = One & "|" & Shown
            """, """
            Sub Written(name As String, ParamArray items())
                Dim i
                Open Environ("TEMP") & "\" & name & ".xml" For Output As #1
                Print #1, "<shop>";
                For Each i In items: Print #1, "<item><what>" & i & "</what></item>";: Next
                Print #1, "</shop>"
                Close #1
            End Sub

            Function Shown() As String
                Dim url As String
                url = ActiveWorkbook.XmlMaps(1).DataBinding.SourceUrl
                Shown = " " & ActiveSheet.UsedRange.Address(False, False) & " " & Range("A2").Value & " " & ActiveWorkbook.Connections.Count & " " & Mid(url, InStrRev(url, "\") + 1)
            End Function

            """);
        Is("a document refreshed through its connection", "0 A1:A3 Pens 1 items.xml|items|3||Wahr| A1:A4 Paper 1 items.xml| A1:A4 Paper 0 |5| A1:A4 Paper 1 other.xml|0| A1:A4 Paper 1 items.xml| A1:A2 Text 1 items.xml",
            told.Replace("True", "Wahr", StringComparison.Ordinal));

        (told, _) = Ran("""
                Dim b As Workbook
                Set b = Workbooks.Add
                One = b.Styles("Normal").Font.Size
                b.Styles("Normal").Font.Size = 14
                One = Told(One, b.Worksheets(1).Range("A1").Font.Size, b.Styles("Normal").Font.Size)
                b.Close False
            """);
        Is("the style Normal of a new workbook", "11|14|14", told);

        (told, at) = Ran("""
                Dim a As Window, b As Window
                Set a = ActiveWindow
                a.Zoom = 80
                Set b = ActiveWorkbook.NewWindow
                One = Told(ActiveWorkbook.Windows.Count, a.WindowNumber, b.WindowNumber, a.Index, b.Index, b.Zoom, Right(b.Caption, 5), Windows(1).WindowNumber)
                b.DisplayGridlines = False: b.View = xlPageBreakPreview: b.Zoom = 70
                One = One & "|" & Told(a.DisplayGridlines, a.View, a.Zoom, b.View, b.Zoom)
                a.Activate
                One = One & "|" & Told(ActiveWindow.WindowNumber, b.Index)
                a.NewWindow.Close
                One = One & "|" & Told(ActiveWorkbook.Windows.Count, ActiveWindow.WindowNumber)
                a.Close
                One = One & "|" & Told(b.WindowNumber, b.Zoom, ActiveWindow.View, InStr(b.Caption, "  -  "))
                b.NewWindow.DisplayHeadings = False
            """);
        told = told.Replace("False", "Falsch", StringComparison.Ordinal).Replace("True", "Wahr", StringComparison.Ordinal);
        Is("several windows of a workbook", "2|1|2|2|1|100| -  2|2|Wahr|1|80|2|70|1|2|2|1|1|70|2|0", told);
        Is("the windows in the file", ("2", "70 False PageBreaks True; 100 True Normal False"), (Saved(at.Book).Workbook.Windows.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            string.Join("; ", Enumerable.Range(0, 2).Select(n => Saved(at.Book).ViewIn(n)).Select(v => $"{v.Zoom} {v.GridLines} {v.Mode} {v.Headings}"))));

        (told, at) = Ran(Table + """
                pt.CalculatedFields.Add "Price", "=Amount/Units", True
                pt.AddDataField pt.PivotFields("Price"), "Each"
                pt.CalculatedFields.Item("Price").Formula = "=Amount*2"
                On Error Resume Next
                pt.CalculatedFields.Item("Price").Formula = "=Price*2"
                One = Told(Err.Number, pt.CalculatedFields.Item(1).Formula, pt.GetPivotData("Each", "Region", "West").Value)
            """);
        Is("another formula of a calculated field", "1004|=Amount*2|520", told);
        Is("the formula in the file", "Amount*2", Saved(at.Book).PivotTables[0].Field("Price")!.Formula!.TrimStart('='));

        (told, at) = Ran("""
                Range("A1:B2").Value = 1: Range("A2:XFD2").Locked = False
                ActiveSheet.Protect AllowDeletingRows:=True, AllowFormattingCells:=True
                On Error Resume Next
                Range("A1").Font.Bold = True: One = Told(Err.Number): Err.Clear
                Range("A1").Locked = False: One = One & "|" & Err.Number: Err.Clear
                Rows(1).Delete: One = One & "|" & Err.Number: Err.Clear
                Rows(2).Delete: One = One & "|" & Err.Number & "|" & Range("A2").Value: Err.Clear
                ActiveSheet.Unprotect: ActiveSheet.Protect UserInterfaceOnly:=True
                Range("A1").Value = 7: One = One & "|" & Err.Number: Err.Clear
                Range("A1").AddComment "no": One = One & "|" & Err.Number: Err.Clear
            """);
        Is("what a protection keeps", "0|1004|1004|0||0|1004", told);

        Looks();
        OneStep("the data model with a pivot table", Cube.Replace("    Fill\r\n", "", StringComparison.Ordinal).Replace("    Fill\n", "", StringComparison.Ordinal), "    Fill");
        OneStep("cells bound to XML", Mapped);
    }

    /// <summary>What a workbook has once for all its sheets, and the picture behind the cells of one.</summary>
    void Looks()
    {
        var other = Workbook.Create();
        other.Theme = other.Theme with { Name = "Ours", Colors = [.. other.Theme.Colors.Select((c, i) => i == 4 ? 0x010203u : c)], HeadingFont = "Georgia" };
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.SetNumberFormat("A1", "0.0000\"x\"");
        sheet["A1"] = 2;
        sheet.SetFormula("B1", "C1");
        sheet.SetFormula("C1", "B1+1");
        book.Calculate();
        Is("a cell of the circle", "B1", sheet.CircularReference?.ToString());

        var had = book.Theme.Name;
        book.History.Begin("a theme");
        book.ApplyTheme(other.ToArray());
        Is("the theme of another workbook", ("Ours", 0x010203u, "Georgia"), (book.Theme.Name, book.Theme.Colors[4], book.Theme.HeadingFont));
        Is("the theme in the file", ("Ours", 0x010203u, "Georgia"), (Saved(book).Workbook.Theme.Name, Saved(book).Workbook.Theme.Colors[4], Saved(book).Workbook.Theme.HeadingFont));
        book.History.Undo();
        Is("the theme it had", (had, false), (book.Theme.Name, book.Theme.Colors[4] == 0x010203));

        book.History.Begin("a format");
        book.DeleteNumberFormat("0.0000\"x\"");
        Is("cells of a deleted format", ("General", "2"), (sheet.DisplayFormat("A1").NumberFormatCode, sheet.Text("A1")));
        book.History.Undo();
        Is("the format again", ("0.0000\"x\"", "2.0000x"), (sheet.DisplayFormat("A1").NumberFormatCode, sheet.Text("A1").Replace(',', '.')));
        Refused<InvalidOperationException>("a format of Excel's own", () => book.DeleteNumberFormat("0.00"));
    }
}
