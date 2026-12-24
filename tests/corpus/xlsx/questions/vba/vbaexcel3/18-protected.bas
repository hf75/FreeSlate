' What a macro may do on a protected sheet, step by step: which of the steps fail for each allowance. And what pivot tables look like when a filter of values leaves nothing.
Option Explicit

Private n As Long
Private failed As String

Private Sub Mark()
    n = n + 1
    If Err.Number <> 0 Then failed = failed & " " & n & IIf(Err.Number <> 1004, "(" & Err.Number & ")", "")
    Err.Clear
End Sub

Private Sub Try(ws As Worksheet)
    Dim r As Range
    On Error Resume Next
    Set r = ws.Range("B2:C3"): Err.Clear: n = 0: failed = ""
    r.Locked = False: Mark: r.FormulaHidden = True: Mark: r.NumberFormat = "0.00": Mark: r.Font.Bold = True: Mark: r.Interior.Color = vbRed: Mark: r.Borders.LineStyle = xlContinuous: Mark
    r.HorizontalAlignment = xlCenter: Mark: r.MergeCells = True: Mark: r.UnMerge: Mark: r.Merge: Mark: r.Style = "Normal": Mark: r.ClearFormats: Mark: r.WrapText = True: Mark
    r.ColumnWidth = 20: Mark: r.RowHeight = 20: Mark: ws.Columns(2).Hidden = True: Mark: ws.Columns(2).AutoFit: Mark: ws.Rows(2).Hidden = True: Mark: ws.Rows(2).Hidden = False: Mark: ws.Columns(2).NumberFormat = "0": Mark
    r.FormatConditions.Add xlCellValue, xlGreater, "=5": Mark: r.Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5: Mark: r.Cells(1).AddComment "x": Mark
    ws.Rows(3).Insert: Mark: ws.Columns(3).Insert: Mark: ws.Range("B2").Insert xlShiftDown: Mark: ws.Rows(3).Delete: Mark: ws.Columns(3).Delete: Mark
    ws.Hyperlinks.Add r.Cells(1), "", "Data!A1": Mark: r.Cells(1).Hyperlinks.Delete: Mark: r.Sort r.Cells(1): Mark: r.AutoFilter: Mark: ws.Rows("2:3").Group: Mark: ws.PageSetup.PrintArea = "A1": Mark
    r.Copy ws.Range("F1"): Mark: ws.Range("H1:H2").Copy ws.Range("J1"): Mark: ws.Range("H1:H2").Formula = "=1": Mark: ws.Range("H1").ClearContents: Mark: ws.Range("H1:H2").FillDown: Mark
    ws.Range("H1:H2").Locked = True: Mark
End Sub

Public Function Steps_That_Fail() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    For i = 0 To 6
        Set ws = Fresh: ws.Range("B2:C3").Value = 1: ws.Range("H1:J5").Locked = False: Err.Clear
        Select Case i
            Case 0: ws.Protect
            Case 1: ws.Protect AllowFormattingCells:=True
            Case 2: ws.Protect AllowFormattingColumns:=True, AllowFormattingRows:=True
            Case 3: ws.Protect AllowInsertingColumns:=True, AllowInsertingRows:=True, AllowInsertingHyperlinks:=True
            Case 4: ws.Protect AllowDeletingColumns:=True, AllowDeletingRows:=True
            Case 5: ws.Protect AllowSorting:=True, AllowFiltering:=True, AllowUsingPivotTables:=True
            Case 6: ws.Protect UserInterfaceOnly:=True
        End Select
        Try ws
        P i & ":" & failed
    Next
    Steps_That_Fail = Done()
End Function

Public Function Merged_While_Protected() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: ws.Protect AllowFormattingCells:=True: Set r = ws.Range("B2:C3")
    r.MergeCells = True: P Err.Number & " " & r.MergeCells: Err.Clear
    r.MergeCells = False: P Err.Number & " " & r.MergeCells: Err.Clear
    ws.Range("E2:F3").HorizontalAlignment = xlCenterAcrossSelection: P Err.Number: Err.Clear
    ws.Unprotect
    ws.Range("H2:I2").Merge: ws.Protect AllowFormattingCells:=True
    ws.Range("H2:I2").MergeCells = False: P Err.Number & " " & ws.Range("H2").MergeCells: Err.Clear
    ws.Unprotect
    Merged_While_Protected = Done()
End Function

Private Sub Look(pt As PivotTable)
    Dim r As Long, k As Long, s As String
    P pt.TableRange1.Address(0, 0)
    For r = 1 To pt.TableRange1.Rows.Count
        s = ""
        For k = 1 To pt.TableRange1.Columns.Count
            s = s & pt.TableRange1.Cells(r, k).Text & ";"
        Next
        P s
    Next
End Sub

Private Function Made(rows As Variant, columns As Variant, Optional datas As Long = 1) As PivotTable
    Dim ws As Worksheet, i As Long, v As Variant
    Set ws = Fresh
    ws.Range("A1:D1").Value = Array("Region", "Rep", "Year", "Amount")
    For i = 2 To 13
        ws.Cells(i, 1).Value = Array("East", "West")(i Mod 2): ws.Cells(i, 2).Value = Array("Ann", "Bob", "Cid")(i Mod 3): ws.Cells(i, 3).Value = 2023 + (i \ 5) Mod 2: ws.Cells(i, 4).Value = i
    Next
    Set Made = ThisWorkbook.PivotCaches.Create(xlDatabase, ws.Range("A1:D13")).CreatePivotTable(ws.Range("G3"), "PT")
    For Each v In rows: Made.PivotFields(v).Orientation = xlRowField: Next
    For Each v In columns: Made.PivotFields(v).Orientation = xlColumnField: Next
    Made.AddDataField Made.PivotFields("Amount"), "Sum", xlSum
    If datas = 2 Then Made.AddDataField Made.PivotFields("Amount"), "Count", xlCount
End Function

Public Function Nothing_Left() As String
    Dim pt As PivotTable
    On Error Resume Next
    Set pt = Made(Array("Rep"), Array("Year")): Er
    pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er: Look pt
    Set pt = Made(Array("Rep"), Array()): pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er: Look pt
    Set pt = Made(Array("Region", "Rep"), Array("Year")): pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er: Look pt
    Set pt = Made(Array("Region"), Array("Year")): pt.PivotFields("Year").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er: Look pt
    Set pt = Made(Array("Rep"), Array("Year"), 2): pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 1500: Er: Look pt
    Set pt = Made(Array("Rep"), Array("Year")): pt.PivotFields("Rep").PivotFilters.Add2 xlCaptionEquals, , "Nobody": Er: Look pt
    Set pt = Made(Array("Rep"), Array("Year")): pt.PivotFields("Rep").PivotFilters.Add2 xlValueIsGreaterThan, pt.DataFields(1), 28: Er: Look pt
    Nothing_Left = Done()
End Function

Public Function Fields_That_Calculate() As String
    Dim pt As PivotTable
    On Error Resume Next
    Set pt = Made(Array("Rep"), Array())
    pt.CalculatedFields.Add "Price", "=Amount*2", True: P Err.Number: Err.Clear
    pt.CalculatedFields.Add "Price", "=Year", True: P Err.Number & " " & pt.CalculatedFields.Count & " " & pt.CalculatedFields.Item(1).Formula: Err.Clear
    pt.CalculatedFields.Add "Bad", "=Foo+1", True: P Err.Number & " " & pt.CalculatedFields.Count: Err.Clear
    pt.CalculatedFields.Item(1).Formula = "=Price*2": P Err.Number & " " & pt.CalculatedFields.Item(1).Formula: Err.Clear
    pt.CalculatedFields.Item(1).Formula = "=Foo": P Err.Number & " " & pt.CalculatedFields.Item(1).Formula: Err.Clear
    pt.AddDataField pt.PivotFields("Price"), "Twice", xlSum: P Err.Number: Err.Clear
    pt.PivotFields("Rep").CalculatedItems.Add "Two", "=Ann+Bob", True: P Err.Number: Err.Clear
    Look pt
    Fields_That_Calculate = Done()
End Function

Public Function Letters_While_Protected() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1"): r.Value = "abc": ws.Range("B1:B2").Value = "abc"
    P ws.Range("B1:B2").Characters.Count: P Err.Number: Err.Clear
    P ws.Range("B1:B2").Characters.Text: P Err.Number: Err.Clear
    ws.Protect
    r.Characters(1, 1).Font.Bold = True: P Err.Number: Err.Clear
    r.Characters.Text = "x": P Err.Number & " " & r.Value: Err.Clear
    r.Characters(1, 1).Insert "x": P Err.Number & " " & r.Value: Err.Clear
    r.Font.Bold = True: P Err.Number: Err.Clear
    P r.Characters(1, 1).Font.Bold: Err.Clear
    ws.Unprotect: ws.Protect AllowFormattingCells:=True
    r.Characters(1, 1).Font.Bold = True: P Err.Number & " " & r.Characters(1, 1).Font.Bold & " " & r.Characters(2, 1).Font.Bold: Err.Clear
    ws.Unprotect
    Letters_While_Protected = Done()
End Function
