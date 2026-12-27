' The commands of Excel 4 for sheets and data: outlines, filters, subtotals, texts in columns, styles, pages, scenarios, arrows, notes, views, windows.
Dim s As Worksheet

Private Function V(ByVal o As Object, ByVal n As String) As String
    Dim r
    On Error Resume Next
    r = CallByName(o, n, VbGet)
    If Err.Number <> 0 Then V = "!" Else V = Told_(r)
    Err.Clear
End Function

Private Function Told_(ByVal r) As String
    Dim i, t
    If IsArray(r) Then
        For i = LBound(r) To UBound(r): t = t & ";" & Told_(r(i)): Next
        Told_ = "{" & Mid(t, 2) & "}"
    ElseIf IsError(r) Then
        Told_ = CStr(r)
    ElseIf IsNull(r) Then
        Told_ = "Null"
    ElseIf VarType(r) = vbDouble Then
        Told_ = CStr(Round(r, 2))
    ElseIf VarType(r) = vbBoolean Then
        Told_ = IIf(r, "T", "F")
    Else
        Told_ = CStr(r)
    End If
End Function

' Runs a command and says what it gives.
Private Function X(ByVal text As String) As String
    Dim r
    On Error Resume Next
    r = ExecuteExcel4Macro(text)
    If Err.Number <> 0 Then X = "E" & Err.Number Else X = Told_(r)
    Err.Clear
End Function

Private Sub Say(ByVal text As String)
    P text & " = " & X(text)
End Sub

' A list of three columns and nine rows in A1:C9.
Private Sub Sheet_()
    Dim w As Workbook, i
    Set w = Workbooks.Add
    Set s = w.Worksheets(1)
    s.Name = "Data"
    w.Styles("Normal").Font.Name = "Arial"
    w.Styles("Normal").Font.Size = 10
    s.Range("A1:C1").Value = Array("Region", "Kind", "Sales")
    For i = 0 To 7
        s.Cells(i + 2, 1).Value = Array("East", "North", "West")(i \ 3)
        s.Cells(i + 2, 2).Value = Array("a", "b")(i Mod 2)
        s.Cells(i + 2, 3).Value = 10 + 7 * i Mod 40
    Next
End Sub

Private Function Rows_(ByVal n As Long) As String
    Dim i
    For i = 1 To n
        If s.Rows(i).Hidden Then Rows_ = Rows_ & "-" Else Rows_ = Rows_ & s.Rows(i).OutlineLevel
    Next
End Function

Private Function Cells_(ByVal area As String) As String
    Dim c, r
    For Each c In s.Range(area).Cells
        If c.Row <> r And r > 0 Then Cells_ = Cells_ & "/"
        r = c.Row
        Cells_ = Cells_ & c.FormulaR1C1 & ";"
    Next
End Function

Function Outlines_() As String
    Sheet_
    On Error Resume Next
    s.Range("A2:A4").Select
    Say "DEMOTE()": P Rows_(9)
    Say "DEMOTE(1)": P Rows_(9)
    Say "PROMOTE(1)": P Rows_(9)
    Say "DEMOTE(2)": P s.Columns(1).OutlineLevel
    Say "PROMOTE(2)": P s.Columns(1).OutlineLevel
    Say "SHOW.DETAIL(1,5,FALSE)": P Rows_(9)
    Say "SHOW.DETAIL(1,5)": P Rows_(9)
    Say "SHOW.LEVELS(1)": P Rows_(9)
    Say "SHOW.LEVELS(2)": P Rows_(9)
    Say "SHOW.LEVELS()"
    Say "SHOW.LEVELS(,1)"
    Say "OUTLINE(TRUE,FALSE,FALSE)": P V(s.Outline, "AutomaticStyles") & V(s.Outline, "SummaryRow") & V(s.Outline, "SummaryColumn")
    Say "OUTLINE(FALSE,TRUE,TRUE)": P V(s.Outline, "AutomaticStyles") & V(s.Outline, "SummaryRow") & V(s.Outline, "SummaryColumn")
    Say "CLEAR.OUTLINE()": P Rows_(9)
    s.Range("C10").Formula = "=SUM(C2:C9)"
    s.Range("A1").Select
    Say "AUTO.OUTLINE()": P Rows_(11)
    Say "OUTLINE(,,,2)": P s.Range("C10").Style.Name
    s.Parent.Close False
    Outlines_ = Done
End Function

Function Subtotals_() As String
    Sheet_
    On Error Resume Next
    s.Range("A1:C9").Select
    Say "SUBTOTAL.CREATE(1,1,3)": P Rows_(14): P Cells_("A1:C14")
    Say "SUBTOTAL.REMOVE()": P Rows_(14): P Cells_("A1:C10")
    Say "SUBTOTAL.CREATE(1,3,{3},TRUE,FALSE,FALSE)": P Rows_(14): P Cells_("A1:C5")
    Say "SUBTOTAL.CREATE(1,2,{2,3},FALSE)": P Rows_(18): P Cells_("A1:C8")
    Say "SUBTOTAL.REMOVE()": P Cells_("A1:C4")
    Say "SUBTOTAL.CREATE(1,12,3)"
    Say "SUBTOTAL.CREATE(9,1,3)"
    s.Parent.Close False
    Subtotals_ = Done
End Function

Function Filters_() As String
    Sheet_
    On Error Resume Next
    s.Range("A1").Select
    Say "FILTER()": P s.AutoFilterMode: P Rows_(9)
    Say "FILTER(1,""North"")": P Rows_(9)
    Say "FILTER(3,"">15"",1,""<40"")": P Rows_(9)
    Say "FILTER(1,""East"",2,""West"")": P Rows_(9)
    Say "FILTER(1)": P Rows_(9)
    Say "FILTER.SHOW.ALL()": P Rows_(9)
    Say "FILTER.SHOW.ALL()"
    Say "FILTER()": P s.AutoFilterMode
    s.Range("E1:E2").Value = Application.Transpose(Array("Kind", "b"))
    Say "FILTER.ADVANCED(1,""R1C1:R9C3"",""R1C5:R2C5"")": P Rows_(9)
    Say "FILTER.SHOW.ALL()"
    Say "FILTER.ADVANCED(2,!R1C1:R9C3,!R1C5:R2C5,!R1C7,FALSE)": P Cells_("G1:I5")
    Say "FILTER.ADVANCED(1,!R1C1:R9C3,!R1C5:R2C5)": P Rows_(9)
    Say "FILTER.SHOW.ALL()"
    Say "FILTER.ADVANCED(2,!R1C1:R9C1,,!R1C11,TRUE)": P Cells_("K1:K5")
    s.Parent.Close False
    Filters_ = Done
End Function

Function Databases_() As String
    Sheet_
    On Error Resume Next
    s.Range("A1:C9").Select
    Say "SET.DATABASE()": P s.Names.Count & s.Parent.Names.Count: P s.Parent.Names(1).Name & " " & s.Parent.Names(1).RefersTo
    s.Range("E1:E2").Value = Application.Transpose(Array("Kind", "b"))
    s.Range("E1:E2").Select
    Say "SET.CRITERIA()": P s.Parent.Names.Count
    s.Range("G1:H1").Value = Array("Sales", "Region")
    s.Range("G1:H1").Select
    Say "SET.EXTRACT()"
    Say "EXTRACT(FALSE)": P Cells_("G1:H6")
    s.Range("A1").Select
    Say "DATA.FIND(TRUE)": P Selection.Address
    Say "DATA.FIND.NEXT()": P Selection.Address
    Say "DATA.FIND.PREV()": P Selection.Address
    Say "DATA.FIND(FALSE)": P Selection.Address
    Say "DATA.DELETE()": P Cells_("A1:C6")
    s.Parent.Close False
    Databases_ = Done
End Function

Function Texts_() As String
    Sheet_
    On Error Resume Next
    s.Range("E1:E3").Value = Application.Transpose(Array("a b,c", "1 2,3", "x  y,z"))
    s.Range("E1:E3").Select
    Say "TEXT.TO.COLUMNS(""R1C7"",1,1,FALSE,FALSE,FALSE,TRUE,TRUE)": P Cells_("G1:J3")
    Say "TEXT.TO.COLUMNS(!R1C11,1,1,TRUE,FALSE,FALSE,FALSE,TRUE)": P Cells_("K1:N3")
    Say "TEXT.TO.COLUMNS(,1,1,FALSE,FALSE,FALSE,TRUE)": P Cells_("E1:G3")
    s.Range("P1:P2").Value = Application.Transpose(Array("ab12cd", "ef34gh"))
    s.Range("P1:P2").Select
    Say "PARSE(""[ab][12][cd]"",!R1C18)": P Cells_("R1:T2")
    Say "PARSE(,!R1C22)": P Cells_("V1:X2")
    s.Range("Z1").Value = "one two three four five six seven eight nine"
    s.Columns("Z").ColumnWidth = 12
    s.Range("Z1:Z6").Select
    Say "JUSTIFY()": P Cells_("Z1:Z6")
    s.Parent.Close False
    Texts_ = Done
End Function

Function Fills_() As String
    Sheet_
    On Error Resume Next
    s.Range("E1").Value = 5: s.Range("E2").Value = 7: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").NumberFormat = "dd.mm.yyyy"
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,0)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    Say "FILL.AUTO(!R1C5:R5C5,0)"
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,1)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,4)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,10)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,9)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E1").Font.Bold = True
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,2)": P Cells_("E1:E5") & " " & Selection.Address(0, 0): P s.Range("E3").Font.Bold & s.Range("E5").Font.Bold
    s.Range("E3:E5").Font.Bold = False
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,3)": P Cells_("E1:E5") & " " & Selection.Address(0, 0): P s.Range("E3").Font.Bold & s.Range("E5").Font.Bold
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,TRUE)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,FALSE)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("E1:E2").Select: Say "FILL.AUTO(!R1C5:R5C5,12)": P Cells_("E1:E5") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,0)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,1)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,5)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,6)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,7)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Range("E3:F8").ClearContents: s.Range("F1").Value = DateSerial(2024, 1, 31): s.Range("F1").Select: Say "FILL.AUTO(!R1C6:R4C6,8)": P Cells_("F1:F4") & " " & Selection.Address(0, 0)
    s.Parent.Worksheets.Add After:=s: s.Parent.Worksheets(1).Select: s.Parent.Worksheets(Array(1, 2)).Select
    s.Range("A1:B2").Select
    Say "FILL.GROUP(1)": P s.Parent.Worksheets(2).Range("A2").Value
    Say "FILL.GROUP(4)"
    Say "UNGROUP.SHEETS()": P ActiveWindow.SelectedSheets.Count
    Say "SELECT.ALL()": P ActiveWindow.SelectedSheets.Count
    Say "UNGROUP.SHEETS()"
    Say "WORKGROUP({""Data""})": P ActiveWindow.SelectedSheets.Count
    s.Parent.Close False
    Fills_ = Done
End Function

Function Consolidates_() As String
    Sheet_
    On Error Resume Next
    s.Range("G1").Select
    Say "CONSOLIDATE({""Data!R1C1:R9C3""},9,TRUE,TRUE,FALSE)": P Cells_("G1:I5")
    s.Range("K1").Select
    Say "CONSOLIDATE({""Data!R1C1:R9C3""},4,TRUE,TRUE)": P Cells_("K1:M4")
    s.Range("O1").Select
    Say "CONSOLIDATE({""Data!R1C1:R9C3""},,TRUE,TRUE)": P Cells_("O1:Q4")
    Say "CONSOLIDATE({""Data!R1C1:R9C3""},14,TRUE,TRUE)"
    s.Parent.Close False
    Consolidates_ = Done
End Function

Function Styles_() As String
    Sheet_
    On Error Resume Next
    s.Range("A1").Font.Bold = True: s.Range("A1").NumberFormat = "0.0"
    s.Range("A1").Select
    Say "DEFINE.STYLE(""Mine"",TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)": P V(s.Parent.Styles("Mine"), "IncludeNumber") & V(s.Parent.Styles("Mine"), "IncludeFont") & V(s.Parent.Styles("Mine"), "IncludeAlignment") & V(s.Parent.Styles("Mine"), "IncludeBorder") & V(s.Parent.Styles("Mine"), "IncludePatterns") & V(s.Parent.Styles("Mine"), "IncludeProtection") & " " & V(s.Parent.Styles("Mine"), "NumberFormat") & " " & V(s.Parent.Styles("Mine").Font, "Bold")
    Say "DEFINE.STYLE(""Mine"",2,""0.00"")": P V(s.Parent.Styles("Mine"), "NumberFormat")
    Say "DEFINE.STYLE(""Mine"",3,""Courier New"",12,FALSE,TRUE,TRUE,FALSE,3)": P V(s.Parent.Styles("Mine").Font, "Name") & V(s.Parent.Styles("Mine").Font, "Size") & V(s.Parent.Styles("Mine").Font, "FontStyle") & V(s.Parent.Styles("Mine").Font, "Underline") & V(s.Parent.Styles("Mine").Font, "ColorIndex")
    Say "DEFINE.STYLE(""Mine"",4,3,TRUE,2)": P V(s.Parent.Styles("Mine"), "HorizontalAlignment") & V(s.Parent.Styles("Mine"), "WrapText") & V(s.Parent.Styles("Mine"), "VerticalAlignment")
    Say "DEFINE.STYLE(""Mine"",5,1,2,0,6)": P s.Parent.Styles("Mine").Borders(xlLeft).LineStyle & " " & s.Parent.Styles("Mine").Borders(xlRight).Weight & " " & s.Parent.Styles("Mine").Borders(xlTop).LineStyle & " " & s.Parent.Styles("Mine").Borders(xlBottom).LineStyle
    Say "DEFINE.STYLE(""Mine"",6,1,6)": P s.Parent.Styles("Mine").Interior.ColorIndex & " " & s.Parent.Styles("Mine").Interior.Pattern
    Say "DEFINE.STYLE(""Mine"",7,FALSE,TRUE)": P V(s.Parent.Styles("Mine"), "Locked") & V(s.Parent.Styles("Mine"), "FormulaHidden")
    Say "DEFINE.STYLE(""Plain"")": P V(s.Parent.Styles("Plain"), "IncludeNumber")
    Say "APPLY.STYLE(""Mine"")": P s.Range("A1").Style.Name
    Say "DELETE.STYLE(""Mine"")": P s.Range("A1").Style.Name
    Say "DELETE.STYLE(""Nope"")"
    s.Range("B2").Select
    Say "FORMAT.AUTO(1)": P s.Range("A1").Font.Bold & s.Range("A1").Borders(xlBottom).LineStyle
    Say "FORMAT.AUTO(0)": P s.Range("A1").Font.Bold
    Say "FORMAT.AUTO(20)"
    Say "STANDARD.WIDTH(12)": P s.StandardWidth
    Say "STYLE(TRUE,TRUE)": P s.Range("B2").Font.Bold & s.Range("B2").Font.Italic
    s.Range("B3").Value = "Hello": s.Range("B3").Select
    Say "ACTIVE.CELL.FONT(""Courier New"",""Bold"",14,,,,,,2,3,,,2,3)": P s.Range("B3").Characters(1, 1).Font.Name & s.Range("B3").Characters(2, 3).Font.Name & s.Range("B3").Characters(2, 3).Font.Size & s.Range("B3").Characters(5, 1).Font.Bold
    s.Parent.Close False
    Styles_ = Done
End Function

Function Pages_() As String
    Sheet_
    On Error Resume Next
    Say "PAGE.SETUP(""&LOne&RTwo"",""Foot &P"",0.5,0.6,0.7,0.8,TRUE,TRUE,TRUE,FALSE,2,9,80,3,2,TRUE,,0.2,0.3,TRUE,TRUE)"
    With s.PageSetup: P .LeftHeader & "|" & .CenterHeader & "|" & .RightHeader & "|" & .LeftFooter & "|" & .CenterFooter: P Told_(.LeftMargin) & " " & Told_(.RightMargin) & " " & Told_(.TopMargin) & " " & Told_(.BottomMargin) & " " & Told_(.HeaderMargin) & " " & Told_(.FooterMargin): P Told_(.PrintHeadings) & Told_(.PrintGridlines) & Told_(.CenterHorizontally) & Told_(.CenterVertically) & .Orientation & .PaperSize & " " & Told_(.Zoom) & " " & .FirstPageNumber & " " & .Order & Told_(.BlackAndWhite) & Told_(.PrintNotes) & Told_(.Draft): End With
    Say "PAGE.SETUP(,,,,,,,,,,1)": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,,,{2,3})": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,,,,""auto"")": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,,,,,1)": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,,,,7,2)": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,1,,{2,3},""auto"",1)": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall) & " " & s.PageSetup.FirstPageNumber & " " & s.PageSetup.Order
    Say "PAGE.SETUP(,,,,,,,,,,,,{2,#N/A})": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall)
    Say "PAGE.SETUP(,,,,,,,,,,,,TRUE)": P Told_(s.PageSetup.Zoom) & " " & Told_(s.PageSetup.FitToPagesWide) & " " & Told_(s.PageSetup.FitToPagesTall)
    Say "PAGE.SETUP(,,,,,,,,,,,,100)": P Told_(s.PageSetup.Zoom)
    Say "SET.PRINT.AREA(!R1C1:R5C3)": P s.PageSetup.PrintArea
    s.Range("A1:B3").Select
    Say "SET.PRINT.AREA()": P s.PageSetup.PrintArea
    Say "SET.PRINT.AREA("""")": P s.PageSetup.PrintArea
    Say "SET.PRINT.TITLES(!R1C1:R2C2)": P s.PageSetup.PrintTitleRows & "|" & s.PageSetup.PrintTitleColumns
    Say "SET.PRINT.TITLES(,!C1)": P s.PageSetup.PrintTitleRows & "|" & s.PageSetup.PrintTitleColumns
    Say "SET.PRINT.TITLES(!R1:R2)": P s.PageSetup.PrintTitleRows & "|" & s.PageSetup.PrintTitleColumns
    Say "SET.PRINT.TITLES("""","""")": P s.PageSetup.PrintTitleRows & "|" & s.PageSetup.PrintTitleColumns
    s.Range("C5").Select
    Say "SET.PAGE.BREAK()": P s.HPageBreaks.Count & s.VPageBreaks.Count
    Say "REMOVE.PAGE.BREAK()": P s.HPageBreaks.Count & s.VPageBreaks.Count
    s.Rows(4).Select
    Say "SET.PAGE.BREAK()": P s.HPageBreaks.Count & s.VPageBreaks.Count
    Say "REMOVE.PAGE.BREAK()": P s.HPageBreaks.Count & s.VPageBreaks.Count
    s.Parent.Close False
    Pages_ = Done
End Function

Function Scenarios_() As String
    Sheet_
    On Error Resume Next
    Say "SCENARIO.GET(1)"
    Say "SCENARIO.CELLS(!R2C3:R3C3)"
    Say "SCENARIO.ADD(""Low"",{1,2})": P s.Scenarios.Count
    Say "SCENARIO.ADD(""High"",{100,200},!R2C3:R3C3,""Best"",FALSE,TRUE)": P s.Scenarios.Count
    Say "SCENARIO.GET(1)"
    Say "SCENARIO.GET(2,""High"")"
    Say "SCENARIO.GET(3)"
    Say "SCENARIO.GET(4,""High"")"
    Say "SCENARIO.GET(5,""High"")"
    Say "SCENARIO.GET(6,""High"")"
    Say "SCENARIO.GET(7,""High"")"
    Say "SCENARIO.GET(9,""High"")"
    Say "SCENARIO.SHOW(""High"")": P Cells_("C2:C3")
    Say "SCENARIO.SHOW.NEXT()": P Cells_("C2:C3")
    Say "SCENARIO.SHOW.NEXT()": P Cells_("C2:C3")
    Say "SCENARIO.EDIT(""Low"",""Lower"",{3,4})": P s.Scenarios(1).Name
    Say "SCENARIO.SHOW(""Lower"")": P Cells_("C2:C3")
    Say "SCENARIO.SHOW(""Nope"")"
    s.Range("C10").Formula = "=SUM(C2:C9)"
    Say "SCENARIO.SUMMARY(!R10C3,1)": P ActiveSheet.Name & " " & ActiveSheet.UsedRange.Address
    s.Select
    Say "SCENARIO.DELETE(""Lower"")": P s.Scenarios.Count
    s.Parent.Close False
    Scenarios_ = Done
End Function

Function Arrows_() As String
    Sheet_
    On Error Resume Next
    s.Range("C10").Formula = "=SUM(C2:C9)": s.Range("D10").Formula = "=C10/0": s.Range("C10").Select
    Say "TRACER.DISPLAY(TRUE,TRUE)": P s.Shapes.Count
    Say "TRACER.NAVIGATE(TRUE,1,1)": P Selection.Address
    s.Range("C10").Select
    Say "TRACER.DISPLAY(FALSE,TRUE)": P s.Shapes.Count
    Say "TRACER.CLEAR()": P s.Shapes.Count
    s.Range("D10").Select
    Say "TRACER.ERROR()": P Selection.Address
    Say "TRACER.CLEAR()"
    s.Parent.Close False
    Arrows_ = Done
End Function

Function Notes_() As String
    Sheet_
    On Error Resume Next
    s.Range("B2").AddComment "one": s.Range("C4").AddComment "two"
    s.Range("A1").Select
    Say "TRAVERSE.NOTES()": P Selection.Address
    s.Range("B2").Select
    Say "HIDECURR.NOTE()": P s.Comments(1).Visible & s.Comments(2).Visible
    Say "HIDECURR.NOTE()": P s.Comments(1).Visible
    Say "HIDEALL.NOTES()": P s.Comments(1).Visible & s.Comments(2).Visible
    Say "HIDEALL.NOTES()": P s.Comments(1).Visible & s.Comments(2).Visible
    Say "DELETE.NOTE()": P s.Comments.Count
    s.Range("B5,C7").Locked = False
    s.Range("A1").Select
    Say "UNLOCKED.NEXT()": P Selection.Address
    Say "UNLOCKED.NEXT()": P Selection.Address
    Say "UNLOCKED.NEXT()": P Selection.Address
    Say "UNLOCKED.PREV()": P Selection.Address
    s.Range("A1").Select
    Say "FORMULA.FIND(""West"",2,1,1)": P Selection.Address
    Say "FORMULA.FIND.NEXT()": P Selection.Address
    Say "FORMULA.FIND.PREV()": P Selection.Address
    Say "SHOW.ACTIVE.CELL()"
    s.Parent.Close False
    Notes_ = Done
End Function

Function Names_() As String
    Sheet_
    On Error Resume Next
    s.Parent.Names.Add "Costs", "=Data!$C$2:$C$9": s.Range("E1").Formula = "=SUM(Data!R2C3:R9C3)": s.Range("E1").Select
    Say "APPLY.NAMES({""Costs""})": P s.Range("E1").Formula
    s.Range("H1").Select
    Say "LIST.NAMES()": P Cells_("H1:I2")
    Say "SUMMARY.INFO(""T"",""S"",""A"",""K"",""C"")": P s.Parent.Title & s.Parent.Subject & s.Parent.Keywords & s.Parent.Comments
    Say "EDIT.COLOR(5,10,20,30)": P s.Parent.Colors(5)
    Say "COLOR.PALETTE("""")": P s.Parent.Colors(5)
    Say "EDIT.COLOR(60,1,2,3)"
    Say "VIEW.DEFINE(""One"",TRUE,FALSE)": P s.Parent.CustomViews.Count
    Say "VIEW.GET(1)"
    Say "VIEW.GET(2,""One"")"
    Say "VIEW.GET(3,""One"")"
    Say "VIEW.SHOW(""One"")"
    Say "VIEW.SHOW(""Two"")"
    Say "VIEW.DELETE(""One"")": P s.Parent.CustomViews.Count
    Say "VIEW.GET(1)"
    Say "LINKS()"
    s.Range("K1").Formula = "='C:\nothing\[Other.xlsx]Sheet'!A1"
    Say "LINKS()"
    Say "GET.LINK.INFO(""C:\nothing\Other.xlsx"",1)"
    Say "OPTIONS.LISTS.GET(1)"
    Say "OPTIONS.LISTS.GET({""Nope"",""Nay""})"
    Say "OPTIONS.LISTS.GET(99)"
    s.Parent.Close False
    Names_ = Done
End Function

Function Windows_() As String
    Sheet_
    On Error Resume Next
    Say "NEW.WINDOW()": P s.Parent.Windows.Count
    Say "WINDOW.TITLE(""Mine"")": P ActiveWindow.Caption
    Say "WORKBOOK.TAB.SPLIT(0.4)": P ActiveWindow.TabRatio
    s.Parent.Close False
    Windows_ = Done
End Function

Function Options_() As String
    Sheet_
    On Error Resume Next
    Say "OPTIONS.CALCULATION(3,TRUE,50,0.01,FALSE,FALSE,TRUE)": P Application.Calculation & Application.Iteration & Application.MaxIterations & Application.MaxChange & s.Parent.Date1904
    Say "OPTIONS.CALCULATION(1,FALSE,100,0.001,TRUE,FALSE,FALSE)": P Application.Calculation & Application.Iteration & Application.MaxIterations & Application.MaxChange & s.Parent.Date1904
    Say "OPTIONS.VIEW(,,,,,,TRUE,FALSE,3,FALSE,FALSE,FALSE,FALSE,FALSE,FALSE)": With ActiveWindow: P .DisplayFormulas & .DisplayGridlines & .GridlineColorIndex & .DisplayHeadings & .DisplayOutline & .DisplayZeros & .DisplayHorizontalScrollBar & .DisplayVerticalScrollBar & .DisplayWorkbookTabs: End With
    Say "WORKBOOK.OPTIONS(""Data"",,""Facts"")": P s.Name
    s.Parent.Close False
    Options_ = Done
End Function

Function News_() As String
    Sheet_
    On Error Resume Next
    Say "NEW(1,,TRUE)": P s.Parent.Sheets.Count
    Say "NEW(5)": P ActiveWorkbook.Name = s.Parent.Name
    If Not ActiveWorkbook Is s.Parent Then ActiveWorkbook.Close False
    s.Parent.Close False
    News_ = Done
End Function

Function Handlers_() As String
    Sheet_
    On Error Resume Next
    Say "ON.KEY(""{F5}"",""Nothing_"")"
    Say "ON.KEY(""{F5}"")"
    Say "ON.SHEET(""Data"",""Nothing_"",TRUE)": P s.OnSheetActivate
    Say "ON.SHEET(""Data"")": P s.OnSheetActivate
    Say "ON.ENTRY(""Data"",""Nothing_"")": P s.OnEntry
    Say "ON.ENTRY(""Data"")": P s.OnEntry
    Say "ON.DOUBLECLICK(""Data"",""Nothing_"")": P s.OnDoubleClick
    Say "ON.DOUBLECLICK(""Data"")"
    Say "ON.RECALC(""Data"",""Nothing_"")": P s.OnCalculate
    Say "ON.RECALC(""Data"")"
    Say "ON.DATA(""Data"",""Nothing_"")": P s.OnData
    Say "ON.DATA(""Data"")"
    s.Parent.Close False
    Handlers_ = Done
End Function
