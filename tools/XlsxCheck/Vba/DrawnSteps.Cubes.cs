namespace XlsxCheck.Vba;

// Pivot tables on the data model by macros: named sets of members, an item shown by another field, dates by their periods, charts that show no table of a sheet.
public sealed partial class DrawnSteps
{
    const string Cubes = """
        Dim r As String

        Sub Note(what As String)
            r = r & what & IIf(Err.Number = 0, "", ": " & Err.Number) & vbLf
            Err.Clear
        End Sub

        Sub Say(what As String, value)
            r = r & what & " = " & value & vbLf
        End Sub

        Sub Shown(pt, what As String)
            Dim c, t
            For Each c In pt.TableRange1.Cells
                t = t & c.Text & ","
            Next
            r = r & what & ": " & pt.TableRange1.Address(False, False) & " " & t
            t = ""
            For Each c In pt.RowFields: t = t & " " & c.Name & "/" & c.Caption: Next
            r = r & t & vbLf
            Err.Clear
        End Sub

        Function Joined(a) As String
            Dim v
            For Each v In a: Joined = Joined & v & ",": Next
        End Function

        Function Cube()
            Dim ws, i
            Set ws = ActiveSheet
            ws.Range("A1:D1").Value = Array("Region", "Item", "Units", "Day")
            For i = 1 To 12
                ws.Cells(i + 1, 1).Value = Array("East", "West", "North")(i Mod 3)
                ws.Cells(i + 1, 2).Value = Array("Pen", "Ink")(i Mod 2)
                ws.Cells(i + 1, 3).Value = i
                ws.Cells(i + 1, 4).Value = DateSerial(2024, i * 2, 5)
            Next
            ws.ListObjects.Add(1, ws.Range("A1:D13"), , 1).Name = "Sales"
            With ActiveWorkbook
                .Connections.Add2 "Sales in the model", "", "WORKSHEET;" & .FullName, .Name & "!Sales", 7, True, False
                .Model.ModelMeasures.Add "Total", .Model.ModelTables("Sales"), "SUM(Sales[Units])", .Model.ModelFormatWholeNumber(True)
                Set Cube = .PivotCaches.Create(2, .Connections("ThisWorkbookDataModel"), 8).CreatePivotTable(ws.Range("G3"), "Cube", , 8)
            End With
            Cube.AddDataField Cube.CubeFields("[Measures].[Total]"), "Units in all"
        End Function

        Function Sets() As String
            Dim pt, m, f, d
            Set pt = Cube()
            On Error Resume Next
            Set m = pt.CalculatedMembers.Add("[Two]", "{[Sales].[Region].&[West],[Sales].[Region].&[East]}", , 1): Note "Add"
            Say "counted", pt.CalculatedMembers.Count & " " & pt.CubeFields.Count
            Say "the member", m.Name & " " & m.Formula & " " & m.Type & " " & m.SolveOrder & " '" & m.DisplayFolder & "' '" & m.MeasureGroup & "' " & m.NumberFormat
            Say "its settings", m.Dynamic & " " & m.HierarchizeDistinct & " " & m.IsValid
            Say "", m.SourceName: Note "SourceName"
            Say "", pt.CalculatedMembers("Two").Name: Note "by its short name"
            Set f = pt.CubeFields.AddSet("[Two]", "Two regions"): Note "AddSet"
            Say "the field", pt.CubeFields.Count & " " & f.Name & " " & f.Caption & " " & f.Value & " " & f.CubeFieldType & " " & f.CubeFieldSubType & " " & f.Orientation
            Say "its settings", f.FlattenHierarchies & " " & f.HierarchizeDistinct & " " & f.HasMemberProperties & " " & pt.CubeFields(pt.CubeFields.Count).Name
            pt.CubeFields.AddSet "[Two]", "Again": Note "AddSet again"
            f.Orientation = 1: Note "on the rows"
            Shown pt, "set"
            f.HierarchizeDistinct = False: Note "in its order"
            Shown pt, "set"
            m.HierarchizeDistinct = True: Note "in the model's"
            Shown pt, "set"
            f.Orientation = 3: Note "above"
            f.Orientation = 4: Note "as data"
            pt.CalculatedMembers.Add "[Sales].[Region].[Both]", "[Sales].[Region].&[West]+[Sales].[Region].&[East]", 0, 0: Note "a member"
            pt.CalculatedMembers.AddCalculatedMember "[Measures].[Twice]", "2*[Measures].[Total]", 0, 2: Note "a measure"
            pt.CalculatedMembers.Add "[Bad]", "{[Sales].[Region].&[Nowhere", , 1: Note "nonsense"
            pt.CalculatedMembers.Add "Three", "{[Sales].[Item].&[Pen]}", , 1: Note "without brackets"
            Say "second", pt.CalculatedMembers(2).Name
            pt.CalculatedMembers.Add "[Two]", "{[Sales].[Item].&[Pen]}", , 1: Note "the same name"
            pt.CalculatedMembers.Add "[Four]", "{([Sales].[Region].&[West],[Sales].[Item].&[Pen])}", , 1, False, "My sets", False: Note "of two columns"
            Say "folder", pt.CalculatedMembers("[Four]").DisplayFolder
            Set d = pt.CubeFields.AddSet("[Four]", "Four")
            d.Orientation = 1: Note "beside the first"
            f.Orientation = 0
            d.Orientation = 1: Note "alone"
            Shown pt, "both"
            d.Orientation = 0
            f.Delete: Note "Delete"
            Say "counted", pt.CalculatedMembers.Count & " " & pt.CubeFields.Count
            Say "", f.Name: Note "its name"
            pt.CubeFields.AddSet "[Nothing]", "x": Note "AddSet of none"
            pt.CubeFields.AddSet "[Two]", "Again": Note "AddSet once more"
            Say "counted", pt.CalculatedMembers.Count & " " & pt.CubeFields.Count
            Sets = r
        End Function

        Function Jumps() As String
            Dim pt, c
            Set pt = Cube()
            On Error Resume Next
            pt.CubeFields("[Sales].[Region]").Orientation = 1
            pt.RowFields(1).PivotItems(3).DrillTo "[Sales].[Item].[Item]": Note "PivotItem.DrillTo"
            pt.DrillTo pt.RowFields(1).PivotItems(3), pt.CubeFields("[Sales].[Item]"): Note "DrillTo"
            Shown pt, "West by items"
            Say "above", pt.PageFields(1).Name & " " & pt.PageFields(1).CurrentPageName
            pt.DrillTo pt.RowFields(1).PivotItems(1), pt.CubeFields("[Sales].[Item]"): Note "to the same"
            pt.DrillTo pt.RowFields(1).PivotItems(1), pt.CubeFields("[Measures].[Total]"): Note "to a measure"
            pt.DrillTo pt.RowFields(1).PivotItems(1), pt.CubeFields("[Sales].[Region]"): Note "back"
            Shown pt, "Ink in the West"
            pt.DrillDown pt.RowFields(1).PivotItems(1): Note "DrillDown"
            pt.DrillUp pt.RowFields(1).PivotItems(1): Note "DrillUp"
            pt.CubeFields("[Sales].[Region]").Orientation = 0
            pt.CubeFields("[Sales].[Item]").Orientation = 0
            pt.CubeFields("[Sales].[Region]").Orientation = 3
            pt.CubeFields("[Sales].[Region]").CurrentPageName = "[Sales].[Region].&[West]"
            pt.CubeFields("[Sales].[Region]").Orientation = 1
            Shown pt, "moved"
            pt.CubeFields("[Sales].[Region]").Orientation = 0
            pt.CubeFields("[Sales].[Day]").AutoGroup 1: Note "AutoGroup without a place"
            pt.CubeFields("[Sales].[Region]").AutoGroup 1, 1: Note "AutoGroup of texts"
            pt.CubeFields("[Sales].[Day]").AutoGroup 1, 1: Note "AutoGroup"
            Shown pt, "years"
            Jumps = r
        End Function

        Function Alone() As String
            Dim pt, s, m, b
            Set b = ActiveWorkbook
            Set pt = Cube()
            On Error Resume Next
            Say "tables of the workbook", b.PivotTables.Count
            Set s = b.PivotCaches.Create(2, b.Connections("ThisWorkbookDataModel"), 8).CreatePivotChart(ActiveSheet, 57, 300, 200, 320, 180): Note "CreatePivotChart"
            Say "shape", s.Name & " " & s.Left & " " & s.Top & " " & s.Width & " " & s.Height & " " & s.Type & " " & s.Chart.ChartType
            Set m = s.Chart.PivotLayout.PivotTable
            Say "table", m.Name & " " & b.PivotTables.Count & " " & b.PivotTables(1).Name & " " & TypeName(b.PivotTables) & " " & ActiveSheet.PivotTables.Count & " " & m.Slicers.Count
            Say "", m.TableRange1.Address: Note "its cells"
            m.CubeFields("[Sales].[Item]").Orientation = 1: Note "categories"
            m.CubeFields("[Sales].[Region]").Orientation = 2: Note "series"
            m.AddDataField m.CubeFields("[Measures].[Total]"): Note "values"
            Say "shown", s.Chart.SeriesCollection.Count & " " & s.Chart.SeriesCollection(1).Formula & " " & s.Chart.SeriesCollection(2).Name & " " & Joined(s.Chart.SeriesCollection(2).Values)
            Set s = b.PivotCaches.Create(2, b.Connections("ThisWorkbookDataModel"), 8).CreatePivotChart(ActiveSheet.Name)
            Say "by the sheet's name", s.Width & " " & s.Height & " " & s.Chart.ChartType
            b.PivotCaches.Create(1, ActiveSheet.Range("A1:D13")).CreatePivotChart ActiveSheet: Note "of cells"
            b.PivotCaches.Create(2, b.Connections("ThisWorkbookDataModel"), 8).CreatePivotChart ActiveSheet, -4169: Note "points"
            b.PivotCaches.Create(2, b.Connections("ThisWorkbookDataModel"), 8).CreatePivotChart "Nowhere": Note "no such sheet"
            Alone = r
        End Function
        """;

    /// <summary>What Excel answered to each function of the macros above (`XlsxCheck vba-run`).</summary>
    static readonly (string Function, string Answers)[] CubeAnswers =
    [
        ("Sets", """
            Add
            counted = 1 7
            the member = [Two] {[Sales].[Region].&[West],[Sales].[Region].&[East]} 1 0 '' '' 0
            its settings = Falsch Wahr Wahr
            SourceName: 1004
            by its short name: 5
            AddSet
            the field = 8 [Two] Two regions [Two] 3 3 0
            its settings = Wahr Wahr Falsch [Two]
            AddSet again: 5
            on the rows
            set: G3:H5 Zeilenbeschriftungen,Units in all,East,30,West,22, [Two]/Two regions
            in its order
            set: G3:H5 Zeilenbeschriftungen,Units in all,West,22,East,30, [Two]/Two regions
            in the model's
            set: G3:H5 Zeilenbeschriftungen,Units in all,East,30,West,22, [Two]/Two regions
            above: 1004
            as data: 5
            a member: 1004
            a measure: 1004
            nonsense: 1004
            without brackets
            second = [Three]
            the same name: 1004
            of two columns
            folder = My sets
            beside the first: 1004
            alone
            both: G3:H5 Zeilenbeschriftungen,Units in all,West,,Pen,14, [Four].[Sales].[Region]/Sales [Four].[Sales].[Item]/Sales
            Delete
            counted = 3 8
            its name: 424
            AddSet of none: 1004
            AddSet once more
            counted = 3 9
            """),
        ("Jumps", """
            PivotItem.DrillTo: 1004
            DrillTo
            West by items: G3:H6 Zeilenbeschriftungen,Units in all,Ink,8,Pen,14,Gesamtergebnis,22, [Sales].[Item].[Item]/Item
            above = [Sales].[Region].[Region] [Sales].[Region].&[West]
            to the same: 1004
            to a measure: 1004
            back
            Ink in the West: G3:H5 Zeilenbeschriftungen,Units in all,West,8,Gesamtergebnis,8, [Sales].[Region].[Region]/Region
            DrillDown: 1004
            DrillUp: 1004
            moved: G3:H7 Zeilenbeschriftungen,Units in all,East,30,North,26,West,22,Gesamtergebnis,78, [Sales].[Region].[Region]/Region
            AutoGroup without a place: 5
            AutoGroup of texts
            AutoGroup
            years: G3:H6 Zeilenbeschriftungen,Units in all,2024,21,2025,57,Gesamtergebnis,78, [Sales].[Day (Monat)].[Day (Monat)]/Day (Monat) [Sales].[Day (Quartal)].[Day (Quartal)]/Day (Quartal) [Sales].[Day (Jahr)].[Day (Jahr)]/Day (Jahr)
            """),
        ("Alone", """
            tables of the workbook = 0
            CreatePivotChart
            shape = Chart 1 300 200 320 180 3 57
            table = PivotChartTable1 1 PivotChartTable1 PivotTables 1 0
            its cells: 1004
            categories
            series
            values
            shown = 3 =SERIES("East",{"Ink","Pen"},{12,18},1) North 16,10,
            by the sheet's name = 360 216 51
            of cells: 1004
            points: 1004
            no such sheet: 5
            """),
    ];

    partial void Cubed()
    {
        foreach (var (function, answers) in CubeAnswers)
        {
            var at = new MacroWorkbook([("Module1", Cubes.ReplaceLineEndings("\r\n"))], new DateTime(2026, 1, 15, 9, 0, 0));
            var (wanted, got) = (answers.ReplaceLineEndings("\n").Split('\n'), at.Run(function).Split('\n'));
            for (var i = 0; i < wanted.Length; i++)
                Is($"{function}, line {i + 1}", wanted[i].TrimEnd(), i < got.Length ? got[i].TrimEnd() : "");
        }
    }
}
