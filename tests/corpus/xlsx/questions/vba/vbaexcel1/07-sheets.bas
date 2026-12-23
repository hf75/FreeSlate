' Sheets: added, moved, copied, deleted, hidden, protected, named; what they say of themselves.
'== Module1
Option Explicit
Private w As Workbook

Private Sub Begin()
    Application.EnableEvents = False
    Set w = Workbooks.Add(xlWBATWorksheet)
    w.Sheets(1).Name = "First"
    w.Sheets.Add(After:=w.Sheets(1)).Name = "Second"
    w.Sheets.Add(After:=w.Sheets(2)).Name = "Third"
    w.Sheets(1).Activate
End Sub

Private Sub Finish()
    w.Close False
    Application.EnableEvents = True
End Sub

' The names of the sheets in order.
Private Function Order() As String
    Dim s As Object
    For Each s In w.Sheets
        Order = Order & s.Name & ","
    Next
    Order = Order & ActiveSheet.Name
End Function

Public Function AddedOnes() As String
    On Error Resume Next
    Dim s As Object
    Begin
    Set s = w.Sheets.Add
    P TypeName(s) & ActiveSheet.Index & (s Is ActiveSheet)
    P s.Name <> ""
    s.Name = "A"
    P Order()
    w.Sheets.Add(Before:=w.Sheets("Third")).Name = "B"
    P Order()
    w.Sheets.Add(, w.Sheets("Third")).Name = "C"
    P Order()
    Set s = w.Sheets.Add(Count:=2)
    P s.Index & s.Name & w.Sheets.Count
    Set s = w.Sheets.Add(Type:=xlChart)
    P TypeName(s) & s.Name
    Set s = w.Sheets.Add(Type:=xlWorksheet)
    P TypeName(s)
    Set s = w.Sheets.Add(Type:=xlExcel4MacroSheet)
    P TypeName(s) & s.Name & s.Type
    P w.Sheets.Count & " " & w.Worksheets.Count & " " & w.Charts.Count & " " & w.Excel4MacroSheets.Count
    w.Sheets.Add Before:=w.Sheets(1), After:=w.Sheets(2): P 0
    w.Sheets.Add Count:=0: P 0
    w.Sheets.Add Type:="nothing.xltx": P 0
    w.Sheets.Add Before:="First": P 0
    w.Worksheets.Add After:=w.Worksheets(w.Worksheets.Count): P 0
    P ActiveSheet.Index = w.Sheets.Count
    Finish
    AddedOnes = Done()
End Function

Public Function NewNames() As String
    On Error Resume Next
    Dim s As Object, i As Integer
    Set w = Workbooks.Add(xlWBATWorksheet)
    P w.Sheets(1).Name
    For i = 1 To 3
        P w.Sheets.Add.Name
    Next
    w.Sheets(1).Delete
    P w.Sheets.Add.Name
    w.Sheets(1).Name = "Tabelle9"
    P w.Sheets.Add.Name
    P w.Charts.Add.Name
    P w.Charts.Add.Name
    P w.Sheets.Add.Name
    w.Sheets(1).Copy w.Sheets(1)
    P ActiveSheet.Name
    w.Sheets(1).Copy w.Sheets(1)
    P ActiveSheet.Name
    w.Sheets("Tabelle9").Copy After:=w.Sheets("Tabelle9")
    P ActiveSheet.Name
    w.Sheets("Tabelle9 (2)").Copy After:=w.Sheets("Tabelle9")
    P ActiveSheet.Name
    w.Close False
    NewNames = Done()
End Function

Public Function Moved() As String
    On Error Resume Next
    Begin
    w.Sheets("First").Move After:=w.Sheets("Third"): P 0
    P Order()
    w.Sheets("First").Move Before:=w.Sheets(1): P 0
    P Order()
    w.Sheets("Third").Move w.Sheets("Second"): P 0
    P Order()
    w.Sheets("Third").Move w.Sheets("Third"): P 0
    P Order()
    w.Sheets(Array("First", "Third")).Move After:=w.Sheets(3): P 0
    P Order()
    w.Sheets("First").Range("A1").Value = 5
    w.Sheets("First").Move: P 0
    P ActiveWorkbook Is w
    P ActiveWorkbook.Sheets.Count & ActiveSheet.Name & ActiveSheet.Range("A1").Value
    ActiveWorkbook.Close False
    P Order()
    Finish
    Moved = Done()
End Function

Public Function Copied() As String
    On Error Resume Next
    Begin
    w.Sheets("First").Range("A1").Value = 5
    w.Sheets("First").Range("A2").Formula = "=Second!A1+A1"
    w.Sheets("First").Copy After:=w.Sheets("Third"): P 0
    P Order()
    P ActiveSheet.Range("A2").Formula & ActiveSheet.Range("A2").Value
    w.Sheets("First").Copy: P 0
    P ActiveWorkbook Is w
    P ActiveWorkbook.Sheets.Count & ActiveSheet.Name & ActiveSheet.Range("A1").Value
    P Replace(ActiveSheet.Range("A2").Formula, w.Name, "book")
    ActiveWorkbook.Close False
    w.Sheets(Array("First", "Second")).Copy Before:=w.Sheets(1): P 0
    P Order()
    P w.Sheets(1).Range("A2").Formula
    w.Sheets.Copy: P 0
    P ActiveWorkbook.Sheets.Count
    ActiveWorkbook.Close False
    Finish
    Copied = Done()
End Function

Public Function Deleted() As String
    On Error Resume Next
    Begin
    w.Sheets("Second").Range("A1").Formula = "=First!A1"
    w.Sheets("First").Delete: P 0
    P Order()
    P w.Sheets("Second").Range("A1").Formula
    P w.Sheets("Second").Delete
    P Order()
    P w.Sheets("Third").Delete
    P Order()
    Finish
    Deleted = Done()
End Function

Public Function DeletedMany() As String
    On Error Resume Next
    Begin
    w.Sheets(2).Visible = False
    w.Sheets(Array("First", "Third")).Delete: P 0
    P Order()
    w.Sheets(Array("First", "Second")).Delete: P 0
    P Order()
    w.Sheets("Third").Visible = xlSheetVeryHidden: P 0
    P w.Sheets.Count
    Finish
    DeletedMany = Done()
End Function

Public Function Named() As String
    On Error Resume Next
    Dim s As Worksheet
    Begin
    Set s = w.Sheets(1)
    s.Name = "Second": P 0
    P s.Name
    s.Name = "second": P 0
    P s.Name
    s.Name = "first": P 0
    P s.Name
    s.Name = "": P 0
    s.Name = "a:b": P 0
    s.Name = "a/b": P 0
    s.Name = "a[b": P 0
    s.Name = "'a": P 0
    s.Name = "a'": P 0
    s.Name = "a'b": P 0
    P s.Name
    s.Name = String(31, "x"): P 0
    P Len(s.Name)
    s.Name = String(32, "x"): P 0
    s.Name = 5: P 0
    P s.Name
    s.Name = " ": P 0
    P s.Name
    s.Name = "History": P 0
    P s.Name
    s.Name = "=A1": P 0
    P s.Name
    s.Name = "ä ö": P 0
    P s.Name
    Finish
    Named = Done()
End Function

Public Function Shown() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    P w.Sheets(2).Visible
    w.Sheets(2).Visible = False: P 0
    P w.Sheets(2).Visible
    w.Sheets(2).Activate: P 0
    P ActiveSheet.Name
    w.Sheets(2).Select: P 0
    w.Sheets(2).Visible = xlSheetVeryHidden: P 0
    P w.Sheets(2).Visible
    w.Sheets(2).Visible = True: P 0
    P w.Sheets(2).Visible
    w.Sheets(2).Visible = 5: P 0
    P w.Sheets(2).Visible
    w.Sheets(1).Visible = False: P 0
    P ActiveSheet.Name
    w.Sheets(3).Visible = False: P 0
    P ActiveSheet.Name
    w.Sheets(2).Visible = False: P 0
    P w.Sheets(2).Visible
    r = Empty: r = w.Sheets.Visible: P r
    w.Sheets.Visible = True: P 0
    P w.Sheets(1).Visible & w.Sheets(3).Visible
    r = Empty: r = w.Sheets.Visible: P r
    Finish
    Shown = Done()
End Function

Public Function Places() As String
    On Error Resume Next
    Begin
    P w.Sheets(1).Index & w.Sheets("Third").Index
    P w.Sheets(1).Next.Name
    P w.Sheets(2).Previous.Name
    P w.Sheets(1).Previous Is Nothing
    P w.Sheets(3).Next Is Nothing
    P w.Sheets(1).Type
    P w.Sheets(1).Parent Is w
    P w.Sheets(1).CodeName
    P w.Sheets(2).CodeName
    Finish
    Places = Done()
End Function

Public Function Grouped() As String
    On Error Resume Next
    Begin
    w.Sheets(Array("First", "Third")).Select: P 0
    P ActiveSheet.Name
    P ActiveWindow.SelectedSheets.Count
    P ActiveWindow.SelectedSheets(2).Name
    w.Sheets("Third").Activate: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets("Second").Activate: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets("First").Select: P 0
    w.Sheets("Second").Select False: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets("Third").Select False: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets("Third").Select: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets.Select: P 0
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets(1).Range("B2").Select: P 0
    Selection.Value = 7: P 0
    P w.Sheets(1).Range("B2").Value & "," & w.Sheets(2).Range("B2").Value & "," & w.Sheets(3).Range("B2").Value
    w.Sheets(1).Select: P 0
    w.Sheets(Array("Third", "First")).Select: P 0
    P ActiveSheet.Name
    P w.Sheets(Array("Third", "First"))(1).Name
    P w.Sheets(Array(3, 1)).Item(2).Name
    P TypeName(w.Sheets(Array(3, 1)).Parent)
    P w.Worksheets(Array("Second", "First")).Count
    Finish
    Grouped = Done()
End Function

Public Function FilledAcross() As String
    On Error Resume Next
    Begin
    w.Sheets(1).Range("A1").Value = 5
    w.Sheets(1).Range("A1").Font.Bold = True
    w.Sheets(1).Range("B1").Formula = "=A1*2"
    w.Sheets(Array("First", "Second")).FillAcrossSheets w.Sheets(1).Range("A1:B1"): P 0
    P w.Sheets(2).Range("A1").Value & w.Sheets(2).Range("B1").Formula & w.Sheets(2).Range("A1").Font.Bold
    w.Sheets(Array("First", "Third")).FillAcrossSheets w.Sheets(1).Range("A1:B1"), xlFillWithContents: P 0
    P w.Sheets(3).Range("A1").Value & w.Sheets(3).Range("A1").Font.Bold
    w.Sheets(Array("Second", "Third")).FillAcrossSheets w.Sheets(1).Range("A1:B1"): P 0
    Finish
    FilledAcross = Done()
End Function

Public Function Protection() As String
    On Error Resume Next
    Dim s As Worksheet
    Begin
    Set s = w.Sheets(1)
    P s.ProtectContents & s.ProtectDrawingObjects & s.ProtectScenarios & s.ProtectionMode
    s.Range("A1:B2").Locked = False
    s.Protect "pw": P 0
    P s.ProtectContents & s.ProtectDrawingObjects & s.ProtectScenarios & s.ProtectionMode
    s.Range("A1").Value = 1: P 0
    P s.Range("A1").Value
    s.Range("C3").Value = 1: P 0
    P s.Range("C3").Value
    s.Range("A1").Font.Bold = True: P 0
    s.Rows(1).Insert: P 0
    s.Name = "Other": P 0
    P s.Name
    s.Unprotect "no": P 0
    P s.ProtectContents
    s.Unprotect "PW": P 0
    P s.ProtectContents
    s.Unprotect "pw": P 0
    P s.ProtectContents
    s.Protect UserInterfaceOnly:=True: P 0
    P s.ProtectContents & s.ProtectionMode
    s.Range("C3").Value = 1: P 0
    P s.Range("C3").Value
    s.Protect DrawingObjects:=False, Contents:=True, Scenarios:=False, AllowFormattingCells:=True, AllowSorting:=True: P 0
    P s.ProtectDrawingObjects & s.ProtectScenarios & s.Protection.AllowFormattingCells & s.Protection.AllowSorting & s.Protection.AllowFiltering
    s.Range("A1").Font.Bold = True: P 0
    P s.Range("A1").Font.Bold
    s.Unprotect: P 0
    s.Protect Contents:=False: P 0
    P s.ProtectContents & s.ProtectDrawingObjects
    s.Unprotect: P 0
    P s.EnableSelection
    s.EnableSelection = xlNoSelection: P 0
    P s.EnableSelection
    P s.EnableOutlining & s.EnableAutoFilter & s.EnablePivotTable
    Finish
    Protection = Done()
End Function

Public Function OtherMembers() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Worksheet
    Begin
    Set s = w.Sheets(1)
    P s.StandardWidth
    P s.StandardHeight
    s.StandardWidth = 20: P 0
    P s.StandardWidth
    P s.Columns(5).ColumnWidth
    P s.UsedRange.Address
    s.Range("C3").Value = 1
    s.Range("E9").Value = 1
    P s.UsedRange.Address
    s.Range("E9").ClearContents
    P s.UsedRange.Address
    s.Range("H20").Font.Bold = True
    P s.UsedRange.Address
    P s.ScrollArea
    s.ScrollArea = "A1:C5": P 0
    P s.ScrollArea
    s.Range("F6").Select: P 0
    P ActiveCell.Address
    s.ScrollArea = "": P 0
    P s.ScrollArea
    s.ScrollArea = "nonsense": P 0
    P s.EnableCalculation
    P s.EnableFormatConditionsCalculation
    P s.DisplayPageBreaks
    P s.DisplayRightToLeft
    s.DisplayRightToLeft = True: P 0
    P s.DisplayRightToLeft
    P s.AutoFilterMode & s.FilterMode
    P s.TransitionExpEval & s.TransitionFormEntry
    P s.ConsolidationFunction
    P s.CircularReference Is Nothing
    P s.PrintedCommentPages
    s.ShowAllData: P 0
    P s.Tab.Color
    P s.Tab.ColorIndex
    s.Tab.Color = vbRed: P 0
    P s.Tab.Color & " " & s.Tab.ColorIndex
    s.Tab.ColorIndex = xlNone: P 0
    P s.Tab.Color
    s.Tab.ThemeColor = xlThemeColorAccent1: P 0
    P s.Tab.ThemeColor
    s.Calculate: P 0
    s.ClearArrows: P 0
    s.ClearCircles: P 0
    s.CircleInvalid: P 0
    s.ResetAllPageBreaks: P 0
    s.Activate: P 0
    s.Delete: P 0
    r = Empty: r = s.Name: P r
    Finish
    OtherMembers = Done()
End Function

Public Function Circular() As String
    On Error Resume Next
    Dim s As Worksheet
    Begin
    Set s = w.Sheets(1)
    s.Range("A1").Formula = "=B1+1"
    s.Range("B1").Formula = "=A1+1"
    P s.CircularReference.Address
    P s.Range("A1").Value & "," & s.Range("B1").Value
    Finish
    Circular = Done()
End Function

Public Function CustomProperties() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Worksheet, o As Object
    Begin
    Set s = w.Sheets(1)
    P s.CustomProperties.Count
    Set o = s.CustomProperties.Add("Key", "Value")
    P TypeName(o) & o.Name & o.Value
    s.CustomProperties.Add Name:="Number", Value:=5: P 0
    P s.CustomProperties.Count
    P s.CustomProperties(2).Name & s.CustomProperties(2).Value & TypeName(s.CustomProperties(2).Value)
    r = Empty: r = s.CustomProperties("Key").Value: P r
    r = Empty: r = s.CustomProperties.Item(1): P r
    s.CustomProperties(1).Value = "Other": P 0
    P s.CustomProperties(1).Value
    s.CustomProperties(1).Name = "New": P 0
    P s.CustomProperties(1).Name
    s.CustomProperties(1).Delete: P 0
    P s.CustomProperties.Count & s.CustomProperties(1).Name
    r = Empty: r = s.CustomProperties(9).Name: P r
    Finish
    CustomProperties = Done()
End Function

Public Function RangesOfSheets() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Worksheet
    Begin
    Set s = w.Sheets("Second")
    P s.Range("B2:C3").Address(External:=False)
    P s.Range("B2", "C3").Address
    P s.Range(s.Range("C3"), s.Range("A1")).Address
    P s.Range(s.Cells(1, 1), s.Cells(2, 2)).Address
    s.Range(Cells(1, 1), Cells(2, 2)).Select: P 0
    P s.Range("A1:B2,D4").Address
    P s.Range("A1:C3 B2:D4").Address
    r = Empty: r = s.Range("nonsense").Address: P r
    r = Empty: r = s.Range("First!A1").Address: P r
    r = Empty: r = s.Range("A1:A0").Address: P r
    r = Empty: r = s.Range("XFE1").Address: P r
    r = Empty: r = s.Range("A1048577").Address: P r
    r = Empty: r = s.Range("").Address: P r
    r = Empty: r = s.Range("a1:b2").Address: P r
    r = Empty: r = s.Range("$A$1").Address: P r
    r = Empty: r = s.Range("A:B").Address: P r
    r = Empty: r = s.Range("2:3").Address: P r
    r = Empty: r = s.Range("A1", "C3").Count: P r
    r = Empty: r = s.Range("A1:B2", "D5").Address: P r
    r = Empty: r = s.Range("A1.C3").Address: P r
    r = Empty: r = s.Range("A1..C3").Address: P r
    r = Empty: r = s.Range("A1;C3").Address: P r
    r = Empty: r = s.Range("R1C1").Address: P r
    r = Empty: r = s.Range(1, 2).Address: P r
    r = Empty: r = s.Cells(3).Address: P r
    r = Empty: r = s.Cells(20000).Address: P r
    r = Empty: r = s.Cells(1, "C").Address: P r
    r = Empty: r = s.Cells(0, 1).Address: P r
    r = Empty: r = s.Cells(1048577, 1).Address: P r
    r = Empty: r = s.Cells.Count: P r
    r = Empty: r = s.Cells.CountLarge: P r
    r = Empty: r = s.Rows(3).Address: P r
    r = Empty: r = s.Rows("2:4").Address: P r
    r = Empty: r = s.Columns("B").Address: P r
    r = Empty: r = s.Columns("B:D").Address: P r
    r = Empty: r = s.Columns(2).Address: P r
    r = Empty: r = s.Rows.Count: P r
    r = Empty: r = s.Columns.Count: P r
    Finish
    RangesOfSheets = Done()
End Function

Public Function AddedInOrder() As String
    On Error Resume Next
    Dim s As Object, first As Long
    Begin
    Set s = w.Sheets.Add(After:=w.Sheets("First"), Count:=3)
    P s.Index & ActiveSheet.Index
    s.Name = "Given"
    first = w.Sheets("Second").Index
    P (w.Sheets(2).Name = "Given") & (w.Sheets(first - 1).Name = "Given")
    P Len(w.Sheets(2).Name) > 0 And Val(Mid$(w.Sheets(2).Name, 8)) < Val(Mid$(w.Sheets(3).Name, 8))
    P ActiveWindow.SelectedSheets.Count
    Set s = w.Sheets.Add(Before:=w.Sheets("First"), Count:=3)
    P s.Index & ActiveSheet.Index
    s.Name = "Again"
    P (w.Sheets(1).Name = "Again") & (w.Sheets(3).Name = "Again")
    P ActiveWindow.SelectedSheets.Count
    Finish
    AddedInOrder = Done()
End Function

Public Function SelectedAfterwards() As String
    On Error Resume Next
    Dim v As Workbook
    Begin
    w.Sheets(Array("First", "Second")).Copy After:=w.Sheets("Third")
    P Order() & ActiveWindow.SelectedSheets.Count
    w.Sheets(Array("First", "Third")).Move Before:=w.Sheets("Second")
    P Order() & ActiveWindow.SelectedSheets.Count
    w.Sheets(Array("First", "Third")).Copy
    Set v = ActiveWorkbook
    P v.Sheets.Count & v.Sheets(1).Name & v.Sheets(2).Name & ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Activate
    w.Sheets(Array("Third", "Second")).Copy Before:=v.Sheets(2)
    P v.Sheets.Count & v.Sheets(2).Name & v.Sheets(3).Name & v.Sheets(4).Name & ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Activate
    P ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Sheets(Array("First", "Third")).Move After:=v.Sheets(1)
    P v.Sheets.Count & v.Sheets(2).Name & v.Sheets(3).Name & v.Sheets(4).Name & ActiveSheet.Name & ActiveWindow.SelectedSheets.Count
    w.Activate
    P Order() & ActiveWindow.SelectedSheets.Count
    v.Close False
    Finish
    SelectedAfterwards = Done()
End Function

Public Function KeptObjects() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Worksheet, t As Worksheet, v As Workbook
    Begin
    Set v = Workbooks.Add(xlWBATWorksheet)
    Set s = w.Sheets("Second")
    s.Copy Before:=w.Sheets(1)
    P s.Name & s.Index
    s.Move Before:=w.Sheets(1)
    P s.Name & s.Index
    w.Activate
    Set t = w.Sheets("Third")
    t.Move Before:=v.Sheets(1)
    r = Empty: r = t.Name: P r
    P Err.Number
    v.Close False
    Finish
    KeptObjects = Done()
End Function

Public Function CopiedWithEverything() As String
    On Error Resume Next
    Dim s As Worksheet, v As Workbook
    Begin
    Set s = w.Sheets("Second")
    s.Range("A1").Value = 5
    s.Names.Add "own", "=Second!$A$1"
    s.Protect "x"
    s.Tab.Color = 255
    s.Range("C3").Select
    s.Copy
    Set v = ActiveWorkbook
    P v.Sheets(1).ProtectContents & v.Sheets(1).Tab.Color
    P v.Sheets(1).Names.Count & v.Sheets(1).Names(1).Name & v.Sheets(1).Names(1).RefersTo
    v.Sheets(1).Unprotect "y": P 0
    P v.Sheets(1).ProtectContents
    v.Sheets(1).Unprotect "x": P 0
    P v.Sheets(1).ProtectContents
    P v.Sheets(1).CodeName = ""
    v.Close False
    s.Visible = xlSheetHidden
    w.Sheets(Array("First", "Second")).Copy
    P ActiveWorkbook.Sheets.Count & ActiveSheet.Name
    P ActiveWorkbook.Sheets(2).Visible
    If Not ActiveWorkbook Is w Then ActiveWorkbook.Close False
    Finish
    CopiedWithEverything = Done()
End Function
