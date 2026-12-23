' What a sheet has for its cells: groups and outline, subtotals, protection, ranges one may edit, scenarios, consolidation, the marks of errors.
'== Questions
Option Explicit

Private Function Shut(ws As Worksheet, last As Long) As String
    Dim i As Long
    For i = 1 To last
        Shut = Shut & IIf(ws.Rows(i).Hidden, "-", "x")
    Next
End Function

Private Function Levels(ws As Worksheet, last As Long) As String
    Dim i As Long
    For i = 1 To last
        Levels = Levels & ws.Rows(i).OutlineLevel
    Next
End Function

Public Function Groups() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C12").Value = 1
    P ws.Rows(3).OutlineLevel: Er: P ws.Outline.SummaryRow: Er: P ws.Outline.SummaryColumn: Er: P ws.Outline.AutomaticStyles: Er
    P ws.Rows("2:4").Group: Er: P Levels(ws, 12): Er
    P ws.Rows("3:3").Group: Er: P Levels(ws, 12): Er
    P ws.Range("A7:B8").Group: Er: P Levels(ws, 12): Er
    P ws.Range("A7:A8").EntireRow.Group: Er: P Levels(ws, 12): Er
    P ws.Columns("B:C").Group: Er: P ws.Columns(2).OutlineLevel: Er: P ws.Columns(4).OutlineLevel: Er
    P ws.Rows(5).ShowDetail: Er: P ws.Rows(3).ShowDetail: Er: P ws.Rows(5).Summary: Er: P ws.Rows(4).Summary: Er
    ws.Rows(5).ShowDetail = False: Note: P Shut(ws, 12): Er: P ws.Rows(5).ShowDetail: Er: ws.Rows(5).ShowDetail = True: Note: P Shut(ws, 12): Er
    ws.Outline.ShowLevels 1: Note: P Shut(ws, 12): Er: ws.Outline.ShowLevels 2: Note: P Shut(ws, 12): Er: ws.Outline.ShowLevels RowLevels:=8, ColumnLevels:=1: Note: P Shut(ws, 12): Er: P ws.Columns(2).Hidden: Er
    ws.Outline.ShowLevels 9: Note: ws.Outline.ShowLevels: Note
    P ws.Rows("3:3").Ungroup: Er: P Levels(ws, 12): Er: P ws.Rows("11:11").Ungroup: Er
    ws.Rows(10).OutlineLevel = 3: Note: P Levels(ws, 12): Er: ws.Rows(10).OutlineLevel = 9: Note: ws.Rows(10).OutlineLevel = 0: Note
    P ws.Rows("1:4").OutlineLevel: Er: P ws.Range("A3").OutlineLevel: Er
    ws.Outline.SummaryRow = xlSummaryAbove: Note: P ws.Outline.SummaryRow: Er: ws.Rows(1).ShowDetail = False: Note: P Shut(ws, 12): Er
    P ws.Range("A3").ClearOutline: Er: P Levels(ws, 12): Er: P ws.Cells.ClearOutline: Er: P Levels(ws, 12): Er: P Shut(ws, 12): Er
    ws.Cells.Clear: ws.Rows.Hidden = False
    ws.Range("A1:C5").Value = 2: ws.Range("A6:C6").Formula = "=SUM(A1:A5)": ws.Range("D1:D6").Formula = "=SUM(A1:C1)"
    P ws.Range("A1").AutoOutline: Er: P Levels(ws, 8): Er: P ws.Columns(1).OutlineLevel & ws.Columns(3).OutlineLevel & ws.Columns(4).OutlineLevel: Er
    ws.Cells.ClearOutline: P ws.Range("H20").AutoOutline: Er
    P ws.Range("A1:B2,D4").Group: Er
    Groups = Done()
End Function

Public Function Totals() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C7").Value = [{"Town","Kind","Sum";"Bonn","a",1;"Bonn","b",2;"Kiel","a",3;"Kiel","a",4;"Kiel","b",5;"Ulm","b",6}]
    P ws.Range("A1:C7").Subtotal(1, xlSum, Array(3)): Er: P Held(ws.Range("A1:C11")): Er: P Levels(ws, 12): Er
    P ws.Range("A1").Subtotal(GroupBy:=2, Function:=xlCount, TotalList:=Array(3), Replace:=False, PageBreaks:=False, SummaryBelowData:=True): Er: P Held(ws.Range("A1:C19")): Er: P Levels(ws, 20): Er
    P ws.Range("A1").RemoveSubtotal: Er: P Held(ws.Range("A1:C8")): Er: P Levels(ws, 12): Er
    P ws.Range("A1:C7").Subtotal(1, xlAverage, Array(3), True, False, xlSummaryAbove): Er: P Held(ws.Range("A1:C11")): Er: P ws.Outline.SummaryRow: Er
    ws.Range("A1").RemoveSubtotal
    P ws.Range("A1:C7").Subtotal(9, xlSum, Array(3)): Er: P ws.Range("A1:C7").Subtotal(1, xlSum, 3): Er: P ws.Range("H1:H3").Subtotal(1, xlSum, Array(1)): Er: P ws.Range("A1:C7").Subtotal(1, 99, Array(3)): Er
    P Held(ws.Range("A1:C8")): Er
    Totals = Done()
End Function

Public Function Protecting() As String
    Dim ws As Worksheet, a As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:B2").Value = 1: ws.Range("B1").Locked = False: ws.Range("B2").FormulaHidden = True
    P ws.ProtectContents: Er: P ws.ProtectDrawingObjects: Er: P ws.ProtectScenarios: Er: P ws.ProtectionMode: Er: P TypeName(ws.Protection): Er: P ws.Protection.AllowFormattingCells: Er: P ws.EnableSelection: Er: P ws.EnableAutoFilter: Er: P ws.EnableOutlining: Er
    ws.Protect: Note: P ws.ProtectContents: Er: P ws.ProtectDrawingObjects: Er: P ws.ProtectScenarios: Er: P ws.ProtectionMode: Er
    ws.Range("A1").Value = 2: Note: P ws.Range("A1").Value: Er: ws.Range("B1").Value = 2: Note: P ws.Range("B1").Value: Er: ws.Range("A1:B1").Value = 3: Note: P ws.Range("B1").Value: Er
    ws.Range("A1").ClearContents: Note: ws.Range("A1").Font.Bold = True: Note: ws.Range("B1").Font.Bold = True: Note: ws.Rows(1).Insert: Note: ws.Rows(1).Delete: Note: ws.Columns(1).ColumnWidth = 5: Note: ws.Range("A1").Locked = False: Note: ws.Range("A1").AddComment "x": Note
    P ws.Range("A1").AllowEdit: Er: P ws.Range("B1").AllowEdit: Er: P ws.Range("A1:B1").AllowEdit: Er: P ws.Range("B2").Formula: Er: P ws.Range("B2").FormulaHidden: Er
    ws.Range("A1").Copy ws.Range("B1"): Note: P ws.Range("B1").Locked: Er: ws.Range("A1").Copy ws.Range("C1"): Note
    ws.Range("A1:B2").Merge: Note: ws.Range("A1").Hyperlinks.Add ws.Range("B1"), "https://example.com": Note
    ws.Unprotect: Note: P ws.ProtectContents: Er: ws.Unprotect: Note
    ws.Protect Password:="abc", UserInterfaceOnly:=True, AllowFormattingCells:=True, AllowSorting:=True: Note: P ws.ProtectionMode: Er: P ws.Protection.AllowFormattingCells: Er: P ws.Protection.AllowSorting: Er: P ws.Protection.AllowFiltering: Er: P ws.Protection.AllowInsertingRows: Er: P ws.Protection.AllowDeletingColumns: Er
    ws.Range("A1").Value = 9: Note: P ws.Range("A1").Value: Er
    ws.Unprotect "wrong": Note: P ws.ProtectContents: Er: ws.Unprotect "abc": Note: P ws.ProtectContents: Er
    ws.Protect Contents:=False: Note: P ws.ProtectContents: Er: P ws.ProtectDrawingObjects: Er: ws.Unprotect
    P ws.Protection.AllowEditRanges.Count: Er: Set a = ws.Protection.AllowEditRanges.Add("Mine", ws.Range("A1:A2")): Note: P a.Title: Er: P a.Range.Address: Er: P ws.Protection.AllowEditRanges.Count: Er: P TypeName(a): Er: P a.Users.Count: Er
    ws.Protect: ws.Range("A1").Value = 11: Note: P ws.Range("A1").Value: Er: P ws.Range("A1").AllowEdit: Er: a.Title = "x": Note: ws.Unprotect
    a.Title = "Other": Note: P ws.Protection.AllowEditRanges(1).Title: Er: P ws.Protection.AllowEditRanges("Other").Range.Address: Er: Set a.Range = ws.Range("C1"): Note: P a.Range.Address: Er
    P ws.Protection.AllowEditRanges.Add("Other", ws.Range("D1")): Er: P ws.Protection.AllowEditRanges.Add("has blank", ws.Range("D1")).Title: Er: P ws.Protection.AllowEditRanges(9): Er
    a.Delete: Note: P ws.Protection.AllowEditRanges.Count: Er
    ws.EnableSelection = xlUnlockedCells: Note: P ws.EnableSelection: Er
    Protecting = Done()
End Function

Public Function WhatIf() As String
    Dim ws As Worksheet, s As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Formula = "=A1*A2"
    P ws.Scenarios.Count: Er
    Set s = ws.Scenarios.Add(Name:="Best", ChangingCells:=ws.Range("A1:A2"), Values:=Array(10, 20), Comment:="note", Locked:=True, Hidden:=False): Note: P s.Name: Er: P s.Comment: Er: P s.Locked: Er: P s.Hidden: Er: P s.Index: Er: P s.ChangingCells.Address: Er: P s.Values: Er: P s.Values(1): Er
    ws.Scenarios.Add "Worst", "A1", Array(0): Note: P ws.Scenarios.Count: Er: P ws.Scenarios("Worst").Values: Er: P ws.Scenarios(2).ChangingCells.Address: Er: P Len(ws.Scenarios(2).Comment) > 0: Er
    P ws.Scenarios("Best").Show: Er: P Held(ws.Range("A1:A3")): Er: P ws.Range("A3").Value: Er
    ws.Scenarios(2).Show: P Held(ws.Range("A1:A3")): Er
    P s.ChangeScenario(ws.Range("A2"), Array(7)): Er: P s.ChangingCells.Address: Er: P s.Values: Er: s.Name = "Fair": Note: P ws.Scenarios("Fair").Name: Er
    P ws.Scenarios.Add("Now", ws.Range("A1")).Values: Er
    P ws.Scenarios.Add("Now", ws.Range("A1")): Er: P ws.Scenarios.Add("More", ws.Range("A1:A2"), Array(1)): Er: P ws.Scenarios.Add("Formula", ws.Range("A3"), Array(1)): Er: P ws.Scenarios("none"): Er
    P s.Delete: Er: P ws.Scenarios.Count: Er
    ws.Scenarios(1).Delete: ws.Scenarios(1).Delete: P ws.Scenarios.Count: Er
    P ws.Range("A3").GoalSeek(50, ws.Range("A1")): Er: P ws.Range("A1").Value: Er: P ws.Range("A3").GoalSeek(Goal:=7, ChangingCell:=ws.Range("B9")): Er: P ws.Range("A1").GoalSeek(5, ws.Range("A2")): Er
    ws.Range("D1").Value = 1: ws.Range("D1:D3").DataSeries: ws.Range("E1").Value = "x"
    P ws.Range("H1").Consolidate(Array("Data!R1C1:R2C1", "Data!R1C4:R2C4"), xlSum): Er: P Held(ws.Range("H1:I3")): Er
    ws.Range("K1:L3").Value = [{"","n";"a",1;"b",2}]: ws.Range("N1:O3").Value = [{"","n";"b",5;"c",6}]
    P ws.Range("Q1").Consolidate(Sources:=Array("Data!R1C11:R3C12", "Data!R1C14:R3C15"), Function:=xlSum, TopRow:=True, LeftColumn:=True, CreateLinks:=False): Er: P Held(ws.Range("Q1:R4")): Er
    P ActiveSheet.ConsolidationFunction: Er: P ActiveSheet.ConsolidationSources: Er: P ActiveSheet.ConsolidationOptions: Er
    P ws.Range("Q1").Consolidate(Array("Data!A1:A2"), xlSum): Er
    WhatIf = Done()
End Function

Public Function Marks() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "'5": ws.Range("A2").Formula = "=1/0": ws.Range("A3:A6").Value = 1: ws.Range("B3:B6").Formula = "=A3*2": ws.Range("B5").Formula = "=A5*3": ws.Range("C1").Formula = "=SUM(A3:A5)": ws.Range("C2").Formula = "=D9"
    For i = 1 To 10
        Ps i, ws.Range("A1").Errors(i).Value, ws.Range("A2").Errors(i).Value, ws.Range("B5").Errors(i).Value, ws.Range("C1").Errors(i).Value, ws.Range("C2").Errors(i).Value: Er
    Next
    P ws.Range("A1").Errors(0).Value: Er: P ws.Range("A1").Errors(11).Value: Er: P TypeName(ws.Range("A1").Errors): Er: P TypeName(ws.Range("A1").Errors(1)): Er
    P ws.Range("A1").Errors(xlNumberAsText).Ignore: Er: ws.Range("A1").Errors(xlNumberAsText).Ignore = True: Note: P ws.Range("A1").Errors(xlNumberAsText).Ignore: Er: P ws.Range("A1").Errors(xlNumberAsText).Value: Er
    P ws.Range("A1:A2").Errors(xlNumberAsText).Value: Er
    Marks = Done()
End Function
