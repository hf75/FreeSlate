using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// What macros do with cells and what lies on them, in the words the recorder of Excel writes, each macro taken back as one step. What Excel answers to single members is
/// in questions/vba/vbaexcel2 and compared by `vba`.
/// </summary>
public sealed class CellObjects : SmallSteps
{
    public override string Name => "vba-cells";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Recorded, Found, Tables, Rules, Lying, Sheets, Rich })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    /// <summary>Runs a function in a new workbook, compares what it gives, and takes back what it did as one step.</summary>
    void Runs(string what, string wanted, string code, Action<Workbook>? before = null, Action<Workbook>? after = null)
    {
        var book = Workbook.Create();
        before?.Invoke(book);
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1", "Function Test()\n" + code + "\nEnd Function");
        string Whole() => string.Join('\n', book.Sheets.Select(s => $"{s.Name} {s.Tables.Count()} {s.ConditionalRules.Count} {string.Join(' ', from r in Enumerable.Range(0, 12) from c in Enumerable.Range(0, 8) select $"{s.EntryText(r, c)}/{s.Style(r, c)}")}"));
        var was = Whole();
        book.History.Begin("The step before");
        Is(what, wanted, book.Macros!.Run("Test").ToText());
        after?.Invoke(book);
        book.History.Undo();
        Is(what + ", taken back", was, Whole());
    }

    void Recorded()
    {
        Runs("cells typed, copied and filled", "6|=SUM(R[-3]C:R[-1]C)|=B1*2|12|True|15773696|2", """
                Range("A1").Select
                ActiveCell.FormulaR1C1 = "1"
                Range("A2").Select
                ActiveCell.FormulaR1C1 = "2"
                Range("A1:A2").Select
                Selection.AutoFill Destination:=Range("A1:A3"), Type:=xlFillDefault
                Range("A4").Select
                ActiveCell.FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)"
                Range("A1:A4").Select
                Selection.Copy
                Range("B1").Select
                ActiveSheet.Paste
                Application.CutCopyMode = False
                Range("C1").Select
                ActiveCell.FormulaR1C1 = "=RC[-1]*2"
                Selection.AutoFill Destination:=Range("C1:C4")
                Range("C1:C4").Select
                With Selection.Interior
                    .Pattern = xlSolid
                    .Color = 15773696
                End With
                Selection.Font.Bold = True
                With Selection.Borders(xlEdgeBottom)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                End With
                Test = Range("A4").Value & "|" & Range("B4").FormulaR1C1 & "|" & Range("C1").Formula & "|" & Range("C4").Value & "|" & Range("C2").Font.Bold & "|" & Range("C3").Interior.Color & "|" & Range("C4").Borders(xlEdgeBottom).Weight
            """);
        Runs("values pasted special", "=2*3|6|False|3", """
                Range("A1").Formula = "=2*3"
                Range("A1").Copy
                Range("B1").PasteSpecial Paste:=xlPasteValues
                Application.CutCopyMode = False
                Rows("1:1").Insert Shift:=xlDown
                Columns("A:A").Delete Shift:=xlToLeft
                Range("B5").Value = 3
                Test = "=2*3|" & Range("A2").Value & "|" & Range("A2").HasFormula & "|" & Cells(Rows.Count, 2).End(xlUp).Value
            """);
        Runs("a block of values", "Variant()|4,2|8|$A$1:$B$4|1004", """
                Dim v, r As Long
                ReDim v(1 To 4, 1 To 2)
                For r = 1 To 4
                    v(r, 1) = r: v(r, 2) = r * 2
                Next
                Range("A1:B4").Value = v
                v = Range("A1").CurrentRegion.Value
                Test = TypeName(v) & "|" & UBound(v, 1) & "," & UBound(v, 2) & "|" & v(4, 2) & "|" & ActiveSheet.UsedRange.Address
                On Error Resume Next
                Range("A0").Value = 1
                Test = Test & "|" & Err.Number
            """);
    }

    void Found()
    {
        Runs("everything a text is found in", "$A$2 $A$4 $B$5 |3|x-1", """
                Dim c As Range, first As String
                Range("A2").Value = "a-1": Range("A4").Value = "a-2": Range("B5").Value = "ba-1"
                With Cells
                    Set c = .Find("a-", After:=Range("A1"), LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False)
                    first = c.Address
                    Do
                        Test = Test & c.Address & " "
                        Set c = .FindNext(c)
                    Loop While c.Address <> first
                End With
                Test = Test & "|" & Application.WorksheetFunction.CountA(Cells)
                Columns("A").Replace What:="a", Replacement:="x", LookAt:=xlPart
                Test = Test & "|" & Range("A2").Value
            """);
    }

    void Tables()
    {
        Runs("a list becomes a table, is sorted and filtered", "Table1|Bonn Kiel Ulm |True False False |15|$A$1:$C$6|=SUBTOTAL(109,[Sum])", """
                Dim t As ListObject, r As Range
                Range("A1:C4").Value = [{"Town","Kind","Sum";"Ulm","a",3;"Bonn","b",7;"Kiel","a",5}]
                Set t = ActiveSheet.ListObjects.Add(xlSrcRange, Range("$A$1:$C$4"), , xlYes)
                t.TableStyle = "TableStyleMedium9"
                With t.Sort
                    .SortFields.Clear
                    .SortFields.Add2 Key:=Range("Table1[Sum]"), SortOn:=xlSortOnValues, Order:=xlDescending
                    .Header = xlYes
                    .Apply
                End With
                Test = t.Name & "|"
                For Each r In t.ListColumns(1).DataBodyRange
                    Test = Test & r.Value & " "
                Next
                t.Range.AutoFilter Field:=2, Criteria1:="a"
                Test = Test & "|"
                For Each r In t.ListColumns(1).DataBodyRange
                    Test = Test & r.EntireRow.Hidden & " "
                Next
                t.AutoFilter.ShowAllData
                t.ListRows.Add.Range.Value = Array("Jena", "c", 0)
                t.ShowTotals = True
                Test = Test & "|" & t.TotalsRowRange.Cells(1, 3).Value & "|" & t.Range.Address & "|" & t.TotalsRowRange.Cells(1, 3).Formula
            """);
        Runs("the sort and the filter of a sheet", "3 2 1 |True|2", """
                Dim r As Long
                Range("A1:A4").Value = [{"N";1;2;3}]
                With ActiveWorkbook.Worksheets(1).Sort
                    .SortFields.Clear
                    .SortFields.Add2 Key:=Range("A2:A4"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
                    .SetRange Range("A1:A4")
                    .Header = xlYes
                    .Apply
                End With
                For r = 2 To 4: Test = Test & Cells(r, 1).Value & " ": Next
                Range("A1").AutoFilter Field:=1, Criteria1:=">=2", Operator:=xlAnd
                Test = Test & "|" & ActiveSheet.FilterMode & "|" & Range("A2:A4").SpecialCells(xlCellTypeVisible).Count
            """);
    }

    void Rules()
    {
        Runs("conditional formats", "3|1|=5|13551615|True|13551615", """
                Range("A1:A3").Value = [{3;6;9}]
                Range("A1:A3").Select
                Selection.FormatConditions.Add Type:=xlCellValue, Operator:=xlGreater, Formula1:="=5"
                Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
                With Selection.FormatConditions(1).Interior
                    .PatternColorIndex = xlAutomatic
                    .Color = 13551615
                End With
                Selection.FormatConditions(1).StopIfTrue = True
                Selection.FormatConditions.AddColorScale ColorScaleType:=3
                Selection.FormatConditions.AddDatabar
                With Range("A1:A3").FormatConditions(1)
                    Test = Range("A2").FormatConditions.Count & "|" & .Type & "|" & .Formula1 & "|" & .Interior.Color & "|" & .StopIfTrue & "|" & Range("A2").DisplayFormat.Interior.Color
                End With
            """);
        Runs("a list to choose from", "3|yes,no|True|1004", """
                With Range("A1").Validation
                    .Delete
                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="yes,no"
                    .IgnoreBlank = True
                    .InCellDropdown = True
                    .ErrorTitle = "No"
                    Test = .Type & "|" & .Formula1 & "|" & .Value
                End With
                On Error Resume Next
                Range("A1").Validation.Add Type:=xlValidateWholeNumber, Formula1:="1", Formula2:="2"
                Test = Test & "|" & Err.Number
            """);
    }

    void Lying()
    {
        Runs("notes and links", "Look here|1|https://example.com/|there|0", """
                Range("A1").AddComment "Look here"
                Range("A1").Comment.Visible = False
                ActiveSheet.Hyperlinks.Add Anchor:=Range("B1"), Address:="https://example.com/", TextToDisplay:="there"
                Test = Range("A1").Comment.Text & "|" & ActiveSheet.Comments.Count & "|" & Range("B1").Hyperlinks(1).Address & "|" & Range("B1").Value
                Range("A1").ClearComments
                Test = Test & "|" & ActiveSheet.Comments.Count
            """);
        Runs("rows in groups, merged cells, sparklines", "2|$A$1:$B$1|1|1", """
                Rows("2:3").Group
                Range("A1:B1").Merge
                Range("D1").SparklineGroups.Add Type:=xlSparkLine, SourceData:="A5:C5"
                Test = Rows(2).OutlineLevel & "|" & Range("B1").MergeArea.Address & "|" & Range("D1").SparklineGroups.Count & "|" & Rows(4).OutlineLevel
            """);
    }

    void Sheets()
    {
        Runs("the page, names and scenarios", "$A$1:$C$9|2|$1:$1|A &P|3|Best|1", """
                With ActiveSheet.PageSetup
                    .PrintArea = "$A$1:$C$9"
                    .Orientation = xlLandscape
                    .PrintTitleRows = "$1:$1"
                    .CenterFooter = "A &P"
                    Test = .PrintArea & "|" & .Orientation & "|" & .PrintTitleRows & "|" & .CenterFooter
                End With
                Range("A1:B3").Value = [{"One",1;"Two",2;"Three",3}]
                Range("A1:B3").CreateNames Left:=True
                Test = Test & "|" & Range("Three").Value
                ActiveSheet.Scenarios.Add Name:="Best", ChangingCells:=Range("B1"), Values:=Array(9)
                Test = Test & "|" & ActiveSheet.Scenarios(1).Name & "|" & ActiveSheet.Scenarios.Count
            """);
        Runs("a protected sheet refuses", "1004|1|2", """
                Range("A1").Value = 1
                Range("B1").Locked = False
                ActiveSheet.Protect
                On Error Resume Next
                Range("A1").Value = 5
                Test = Err.Number & "|" & Range("A1").Value
                Range("B1").Value = 2
                Test = Test & "|" & Range("B1").Value
                ActiveSheet.Unprotect
            """);
    }

    void Rich()
    {
        Runs("entities, sorted and filtered by a field, and check boxes", "True|Rome Bern Oslo |False True True |2|False|0", """
                Dim r As Long
                Test = Range("A2:A4").HasRichDataType & "|"
                With ActiveSheet.Sort
                    .SortFields.Clear
                    .SortFields.Add2 Key:=Range("A2:A4"), Order:=xlDescending, SubField:="People"
                    .SetRange Range("A1:A4")
                    .Header = xlYes
                    .Apply
                End With
                For r = 2 To 4: Test = Test & Cells(r, 1).Text & " ": Next
                Range("A1:A4").AutoFilter Field:=1, Criteria1:=">2", SubField:="People"
                Test = Test & "|"
                For r = 2 To 4: Test = Test & Rows(r).Hidden & " ": Next
                Range("C1").CellControl.SetCheckbox
                Test = Test & "|" & Range("C1").CellControl.Type & "|" & Range("C1").Value
                Range("C1").RemoveControls
                Test = Test & "|" & Range("C1").CellControl.Type
            """, book =>
        {
            var sheet = book.Sheets[0];
            sheet["A1"] = "Town";
            foreach (var (row, town, people) in new[] { (1, "Oslo", 1), (2, "Bern", 2), (3, "Rome", 3) })
                sheet[row, 0] = RichValue.Entity(town, [new RichField("People", people)]);
        });
    }
}
