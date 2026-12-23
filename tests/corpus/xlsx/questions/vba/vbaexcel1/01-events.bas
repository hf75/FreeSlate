' The events of a sheet, its workbook and the application: which come, in which order and with which arguments.
'== Listener class
Option Explicit
Public WithEvents app As Application

Private Sub app_NewWorkbook(ByVal Wb As Workbook)
    Note "app NewWorkbook" & " " & BookOf(Wb)
End Sub
Private Sub app_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Note "app SheetSelectionChange" & " " & Sh.Name & " " & Target.Address(0, 0)
End Sub
Private Sub app_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Note "app SheetBeforeDoubleClick" & " " & Sh.Name & " " & Target.Address(0, 0)
End Sub
Private Sub app_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Note "app SheetBeforeRightClick" & " " & Sh.Name & " " & Target.Address(0, 0)
End Sub
Private Sub app_SheetActivate(ByVal Sh As Object)
    Note "app SheetActivate" & " " & SheetOf(Sh)
End Sub
Private Sub app_SheetDeactivate(ByVal Sh As Object)
    Note "app SheetDeactivate" & " " & SheetOf(Sh)
End Sub
Private Sub app_SheetCalculate(ByVal Sh As Object)
    Note "app SheetCalculate" & " " & SheetOf(Sh)
End Sub
Private Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Note "app SheetChange" & " " & SheetOf(Sh) & " " & Target.Address(0, 0)
End Sub
Private Sub app_WorkbookOpen(ByVal Wb As Workbook)
    Note "app WorkbookOpen" & " " & BookOf(Wb)
End Sub
Private Sub app_WorkbookActivate(ByVal Wb As Workbook)
    Note "app WorkbookActivate" & " " & BookOf(Wb)
End Sub
Private Sub app_WorkbookDeactivate(ByVal Wb As Workbook)
    Note "app WorkbookDeactivate" & " " & BookOf(Wb)
End Sub
Private Sub app_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    Note "app WorkbookBeforeClose" & " " & BookOf(Wb)
End Sub
Private Sub app_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Note "app WorkbookBeforeSave" & " " & BookOf(Wb) & " " & SaveAsUI
End Sub
Private Sub app_WorkbookAfterSave(ByVal Wb As Workbook, ByVal Success As Boolean)
    Note "app WorkbookAfterSave" & " " & BookOf(Wb) & " " & Success
End Sub
Private Sub app_WorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
    Note "app WorkbookNewSheet" & " " & BookOf(Wb) & " " & SheetOf(Sh)
End Sub
Private Sub app_WorkbookNewChart(ByVal Wb As Workbook, ByVal Ch As Chart)
    Note "app WorkbookNewChart" & " " & BookOf(Wb)
End Sub
Private Sub app_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    Note "app WindowActivate" & " " & BookOf(Wb)
End Sub
Private Sub app_WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
    Note "app WindowDeactivate" & " " & BookOf(Wb)
End Sub
Private Sub app_WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
    Note "app WindowResize" & " " & BookOf(Wb)
End Sub
Private Sub app_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    Note "app SheetFollowHyperlink" & " " & SheetOf(Sh) & " " & Target.SubAddress
End Sub
Private Sub app_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Note "app SheetPivotTableUpdate" & " " & SheetOf(Sh) & " " & Target.Name
End Sub
Private Sub app_AfterCalculate()
    Note "app AfterCalculate"
End Sub
Private Sub app_SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
    Note "app SheetTableUpdate" & " " & SheetOf(Sh)
End Sub
Private Sub app_SheetBeforeDelete(ByVal Sh As Object)
    Note "app SheetBeforeDelete" & " " & SheetOf(Sh)
End Sub

'== ThisWorkbook
Option Explicit

Private Sub Workbook_Open()
    Note "book Open"
End Sub
Private Sub Workbook_Activate()
    Note "book Activate"
End Sub
Private Sub Workbook_Deactivate()
    Note "book Deactivate"
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Note "book BeforeClose"
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Note "book BeforeSave" & " " & SaveAsUI
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    Note "book AfterSave" & " " & Success
End Sub
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    Note "book NewSheet" & " " & SheetOf(Sh)
End Sub
Private Sub Workbook_NewChart(ByVal Ch As Chart)
    Note "book NewChart"
End Sub
Private Sub Workbook_WindowActivate(ByVal Wn As Window)
    Note "book WindowActivate"
End Sub
Private Sub Workbook_WindowDeactivate(ByVal Wn As Window)
    Note "book WindowDeactivate"
End Sub
Private Sub Workbook_WindowResize(ByVal Wn As Window)
    Note "book WindowResize"
End Sub
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Note "book SheetSelectionChange" & " " & SheetOf(Sh) & " " & Target.Address(0, 0)
End Sub
Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Note "book SheetBeforeDoubleClick" & " " & SheetOf(Sh) & " " & Target.Address(0, 0)
End Sub
Private Sub Workbook_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Note "book SheetBeforeRightClick" & " " & SheetOf(Sh) & " " & Target.Address(0, 0)
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Note "book SheetActivate" & " " & SheetOf(Sh)
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Note "book SheetDeactivate" & " " & SheetOf(Sh)
End Sub
Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Note "book SheetCalculate" & " " & SheetOf(Sh)
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Note "book SheetChange" & " " & SheetOf(Sh) & " " & Target.Address(0, 0)
End Sub
Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    Note "book SheetFollowHyperlink" & " " & SheetOf(Sh) & " " & Target.SubAddress
End Sub
Private Sub Workbook_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Note "book SheetPivotTableUpdate" & " " & SheetOf(Sh) & " " & Target.Name
End Sub
Private Sub Workbook_SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
    Note "book SheetTableUpdate" & " " & SheetOf(Sh)
End Sub
Private Sub Workbook_SheetBeforeDelete(ByVal Sh As Object)
    Note "book SheetBeforeDelete" & " " & SheetOf(Sh)
End Sub

'== Sheet1
Option Explicit

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Note "sheet SelectionChange" & " " & Target.Address(0, 0)
End Sub
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Note "sheet BeforeDoubleClick" & " " & Target.Address(0, 0)
End Sub
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Note "sheet BeforeRightClick" & " " & Target.Address(0, 0)
End Sub
Private Sub Worksheet_Activate()
    Note "sheet Activate"
End Sub
Private Sub Worksheet_Deactivate()
    Note "sheet Deactivate"
End Sub
Private Sub Worksheet_Calculate()
    Note "sheet Calculate"
End Sub
Private Sub Worksheet_Change(ByVal Target As Range)
    Note "sheet Change" & " " & Target.Address(0, 0)
End Sub
Private Sub Worksheet_FollowHyperlink(ByVal Target As Hyperlink)
    Note "sheet FollowHyperlink" & " " & Target.SubAddress
End Sub
Private Sub Worksheet_PivotTableUpdate(ByVal Target As PivotTable)
    Note "sheet PivotTableUpdate" & " " & Target.Name
End Sub
Private Sub Worksheet_TableUpdate(ByVal Target As TableObject)
    Note "sheet TableUpdate"
End Sub
Private Sub Worksheet_BeforeDelete()
    Note "sheet BeforeDelete"
End Sub

'== Module1
Option Explicit

Private notes As String
Private heard As Listener
Private named As Boolean

' Every event writes itself down here.
Public Sub Note(ByVal what As String)
    notes = notes & what & vbLf
End Sub

' What was written down since the last time.
Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
End Function

' The names Excel gives new sheets and workbooks go by how many there were.
Public Function SheetOf(ByVal Sh As Object) As String
    If Sh.Name = "Sheet1" Then SheetOf = "first" Else SheetOf = "other"
    If named Then SheetOf = Sh.Name
End Function

Public Function BookOf(ByVal Wb As Workbook) As String
    If Wb Is ThisWorkbook Then BookOf = "own" Else BookOf = "other"
End Function

' An empty sheet in front, no other, and somebody who listens to the application.
Private Sub Begin()
    Dim i As Long
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set heard = New Listener
    Set heard.app = Application
    ThisWorkbook.Activate
    For i = ThisWorkbook.Sheets.Count To 1 Step -1
        If ThisWorkbook.Sheets(i).Name <> "Sheet1" Then ThisWorkbook.Sheets(i).Delete
    Next
    Sheet1.Activate
    Sheet1.Cells.Clear
    Sheet1.Range("A1").Select
    Application.EnableEvents = True
    notes = ""
End Sub

Public Function ValueEntered() As String
    Begin
    Sheet1.Range("B2").Value = 5
    ValueEntered = Noted()
End Function

Public Function SameValueEntered() As String
    Begin
    Sheet1.Range("B2").Value = 5
    notes = ""
    Sheet1.Range("B2").Value = 5
    SameValueEntered = Noted()
End Function

Public Function FormulaEntered() As String
    Begin
    Sheet1.Range("B2").Formula = "=A1+1"
    FormulaEntered = Noted()
End Function

Public Function ValueReadByFormula() As String
    Begin
    Sheet1.Range("B2").Formula = "=A1+1"
    notes = ""
    Sheet1.Range("A1").Value = 5
    ValueReadByFormula = Noted()
End Function

Public Function ValueReadByFormulaElsewhere() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    other.Range("B2").Formula = "=Sheet1!A1+1"
    Sheet1.Activate
    Application.EnableEvents = True
    Sheet1.Range("A1").Value = 5
    ValueReadByFormulaElsewhere = Noted()
End Function

Public Function AreasEntered() As String
    Begin
    Sheet1.Range("A1:B2,D4").Value = 1
    AreasEntered = Noted()
End Function

Public Function ArrayEntered() As String
    Begin
    Sheet1.Range("A1:C1").Value = Array(1, 2, 3)
    ArrayEntered = Noted()
End Function

Public Function ArrayFormulaEntered() As String
    Begin
    Sheet1.Range("A1:A3").FormulaArray = "=ROW()*2"
    ArrayFormulaEntered = Noted()
End Function

Public Function ContentsCleared() As String
    Begin
    Sheet1.Range("A1:B2").ClearContents
    ContentsCleared = Noted()
End Function

Public Function EverythingCleared() As String
    Begin
    Sheet1.Range("A1:B2").Clear
    EverythingCleared = Noted()
End Function

Public Function FormatsCleared() As String
    Begin
    Sheet1.Range("A1:B2").ClearFormats
    FormatsCleared = Noted()
End Function

Public Function Formatted() As String
    Begin
    Sheet1.Range("A1:B2").Interior.Color = vbRed
    Sheet1.Range("A1:B2").NumberFormat = "0.00"
    Sheet1.Range("A1:B2").Font.Bold = True
    Sheet1.Columns(1).ColumnWidth = 20
    Formatted = Noted()
End Function

Public Function CellsInserted() As String
    Begin
    Sheet1.Range("A1:B2").Insert xlShiftDown
    CellsInserted = Noted()
End Function

Public Function RowsInserted() As String
    Begin
    Sheet1.Rows("2:3").Insert
    RowsInserted = Noted()
End Function

Public Function CellsDeleted() As String
    Begin
    Sheet1.Range("A1:B2").Delete xlShiftUp
    CellsDeleted = Noted()
End Function

Public Function ColumnsDeleted() As String
    Begin
    Sheet1.Columns("B:C").Delete
    ColumnsDeleted = Noted()
End Function

Public Function CellsCopied() As String
    Begin
    Sheet1.Range("A1:B2").Copy Sheet1.Range("D5")
    CellsCopied = Noted()
End Function

Public Function CellsMoved() As String
    Begin
    Sheet1.Range("A1:B2").Cut Sheet1.Range("D5")
    CellsMoved = Noted()
End Function

Public Function CellsMovedToAnotherSheet() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    Sheet1.Range("A1:B2").Cut other.Range("D5")
    CellsMovedToAnotherSheet = Noted()
End Function

Public Function Filled() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = 1
    Sheet1.Range("A2").Value = 2
    Application.EnableEvents = True
    Sheet1.Range("A1:A2").AutoFill Sheet1.Range("A1:A6")
    Filled = Noted()
End Function

Public Function FilledDown() As String
    Begin
    Sheet1.Range("A1:B4").FillDown
    FilledDown = Noted()
End Function

Public Function Sorted() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = 3
    Sheet1.Range("A2").Value = 1
    Application.EnableEvents = True
    Sheet1.Range("A1:A2").Sort Sheet1.Range("A1"), xlAscending
    Sorted = Noted()
End Function

Public Function Replaced() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = "ab"
    Sheet1.Range("A3").Value = "b"
    Sheet1.Range("C3").Value = "bb"
    Application.EnableEvents = True
    Sheet1.Range("A1:C5").Replace "b", "x"
    Replaced = Noted()
End Function

Public Function TextSplit() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = "1;2;3"
    Application.EnableEvents = True
    Sheet1.Range("A1").TextToColumns Destination:=Sheet1.Range("B1"), DataType:=xlDelimited, Semicolon:=True
    TextSplit = Noted()
End Function

Public Function Merged() As String
    Begin
    Sheet1.Range("A1:B2").Merge
    Sheet1.Range("A1:B2").UnMerge
    Merged = Noted()
End Function

Public Function CommentAdded() As String
    Begin
    Sheet1.Range("A1").AddComment "text"
    CommentAdded = Noted()
End Function

Public Function NameAdded() As String
    Begin
    ThisWorkbook.Names.Add "place", "=Sheet1!$A$1"
    ThisWorkbook.Names("place").Delete
    NameAdded = Noted()
End Function

Public Function TableAdded() As String
    Dim t As ListObject
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = "a"
    Sheet1.Range("A2").Value = 1
    Application.EnableEvents = True
    Set t = Sheet1.ListObjects.Add(xlSrcRange, Sheet1.Range("A1:A2"), , xlYes)
    t.ListRows.Add
    TableAdded = Noted()
End Function

Public Function CellSelected() As String
    Begin
    Sheet1.Range("B2").Select
    Sheet1.Range("B2").Select
    Sheet1.Range("B2:C3").Select
    Sheet1.Range("C3").Activate
    Sheet1.Range("F6").Activate
    CellSelected = Noted()
End Function

Public Function GoneTo() As String
    Begin
    Application.Goto Sheet1.Range("D7")
    Application.Goto Sheet1.Range("D7"), True
    GoneTo = Noted()
End Function

Public Function SheetActivated() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    other.Activate
    other.Activate
    Sheet1.Select
    SheetActivated = Noted()
End Function

Public Function SheetsSelected() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    Worksheets(Array(1, 2)).Select
    Worksheets(2).Activate
    Sheet1.Select
    SheetsSelected = Noted()
End Function

Public Function GoneToAnotherSheet() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    Application.Goto other.Range("D7")
    GoneToAnotherSheet = Noted()
End Function

Public Function SheetAdded() As String
    Begin
    Worksheets.Add
    SheetAdded = Noted()
End Function

Public Function SheetsAdded() As String
    Begin
    Worksheets.Add Count:=2
    SheetsAdded = Noted()
End Function

Public Function ChartSheetAdded() As String
    Begin
    Charts.Add
    ChartSheetAdded = Noted()
End Function

Public Function SheetDeleted() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    other.Delete
    SheetDeleted = Noted()
End Function

Public Function SheetBehindDeleted() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    other.Delete
    SheetBehindDeleted = Noted()
End Function

Public Function SheetCopied() As String
    Begin
    Sheet1.Copy After:=Sheet1
    SheetCopied = Noted()
End Function

Public Function SheetMoved() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    other.Move Before:=Sheet1
    SheetMoved = Noted()
End Function

Public Function SheetRenamed() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    other.Name = "New name"
    SheetRenamed = Noted()
End Function

Public Function SheetHidden() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    other.Visible = xlSheetHidden
    other.Visible = xlSheetVisible
    SheetHidden = Noted()
End Function

Public Function WorkbookAdded() As String
    Dim other As Workbook
    Begin
    Set other = Workbooks.Add
    Note "- added"
    other.Worksheets(1).Range("A1").Value = 1
    Note "- entered"
    other.Close False
    WorkbookAdded = Noted()
End Function

Public Function WorkbookActivated() As String
    Dim other As Workbook
    Begin
    Application.EnableEvents = False
    Set other = Workbooks.Add
    Application.EnableEvents = True
    ThisWorkbook.Activate
    Note "- own"
    other.Activate
    Note "- other"
    Application.EnableEvents = False
    other.Close False
    WorkbookActivated = Noted()
End Function

Public Function SavedCopy() As String
    Dim path As String
    Begin
    path = Environ$("TEMP") & "\freeslate-copy.xlsm"
    ThisWorkbook.SaveCopyAs path
    Kill path
    SavedCopy = Noted()
End Function

Public Function OtherSaved() As String
    Dim other As Workbook, path As String
    Begin
    path = Environ$("TEMP") & "\freeslate-other.xlsx"
    Application.EnableEvents = False
    Set other = Workbooks.Add
    Application.EnableEvents = True
    other.SaveAs path, xlOpenXMLWorkbook
    Note "- saved as"
    other.Save
    Note "- saved"
    other.Close False
    Note "- closed"
    Set other = Workbooks.Open(path)
    Note "- opened"
    Application.EnableEvents = False
    other.Close False
    Kill path
    OtherSaved = Noted()
End Function

Public Function Calculated() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("B2").Formula = "=A1+1"
    Application.EnableEvents = True
    Application.Calculate
    Note "- application"
    Sheet1.Calculate
    Note "- sheet"
    Sheet1.Range("B2").Calculate
    Note "- range"
    Application.CalculateFull
    Calculated = Noted()
End Function

Public Function CalculatedByHand() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("B2").Formula = "=A1+1"
    Application.EnableEvents = True
    Application.Calculation = xlCalculationManual
    Sheet1.Range("A1").Value = 3
    Note "- entered"
    Application.Calculate
    Note "- calculated"
    Application.Calculation = xlCalculationAutomatic
    CalculatedByHand = Noted()
End Function

Public Function VolatileCalculated() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("B2").Formula = "=RAND()"
    Application.EnableEvents = True
    Sheet1.Range("D1").Value = 3
    VolatileCalculated = Noted()
End Function

Public Function SwitchedOff() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = 3
    Sheet1.Range("C3").Select
    Application.EnableEvents = True
    SwitchedOff = Noted()
End Function

Public Function LinkFollowed() As String
    Begin
    Sheet1.Hyperlinks.Add Sheet1.Range("A1"), "", "Sheet1!C7", , "there"
    Note "- added"
    Sheet1.Hyperlinks(1).Follow
    LinkFollowed = Noted()
End Function

Public Function SheetCopiedOut() As String
    Dim other As Workbook
    Begin
    Sheet1.Copy
    Set other = ActiveWorkbook
    Note "- copied"
    Application.EnableEvents = False
    other.Close False
    SheetCopiedOut = Noted()
End Function

Public Function SheetMovedOut() As String
    Dim other As Workbook, moving As Worksheet
    Begin
    Application.EnableEvents = False
    Set moving = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    moving.Move
    Set other = ActiveWorkbook
    Note "- moved"
    Application.EnableEvents = False
    other.Close False
    SheetMovedOut = Noted()
End Function

Public Function SheetCopiedToOther() As String
    Dim other As Workbook
    Begin
    Application.EnableEvents = False
    Set other = Workbooks.Add
    ThisWorkbook.Activate
    Application.EnableEvents = True
    Sheet1.Copy Before:=other.Sheets(1)
    Note "- copied"
    Application.EnableEvents = False
    other.Close False
    SheetCopiedToOther = Noted()
End Function

Public Function SheetMovedToOther() As String
    Dim other As Workbook, moving As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Workbooks.Add
    ThisWorkbook.Activate
    Set moving = Worksheets.Add(After:=Sheet1)
    Application.EnableEvents = True
    moving.Move Before:=other.Sheets(1)
    Note "- moved"
    Application.EnableEvents = False
    other.Close False
    SheetMovedToOther = Noted()
End Function

Public Function LastSheetMoved() As String
    Dim other As Workbook
    Begin
    Application.EnableEvents = False
    Set other = Workbooks.Add
    Application.EnableEvents = True
    other.Sheets(1).Move After:=Sheet1
    LastSheetMoved = Noted()
End Function

Public Function SheetsCopied() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Sheet1.Activate
    Application.EnableEvents = True
    Sheets(Array(Sheet1.Name, other.Name)).Copy After:=Sheets(2)
    Note "- copied"
    Sheets(Array(3, 4)).Move Before:=Sheets(1)
    Note "- moved"
    Sheets(Array(1, 2)).Delete
    SheetsCopied = Noted()
End Function

Public Function SeveralCalculated() As String
    Dim other As Worksheet, third As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Set third = Worksheets.Add(Before:=Sheet1)
    other.Range("A1").Formula = "=Sheet1!A1+1"
    third.Range("A1").Formula = "='" & other.Name & "'!A1+1"
    Sheet1.Range("B1").Formula = "='" & third.Name & "'!A1+1"
    Sheet1.Activate
    Application.EnableEvents = True
    Sheet1.Range("A1").Value = 4
    Note "- entered"
    third.Range("C1").Value = 4
    Note "- elsewhere"
    Application.Calculate
    SeveralCalculated = Noted()
End Function

Public Function ReadFromOther() As String
    Dim other As Workbook
    Begin
    Application.EnableEvents = False
    Set other = Workbooks.Add
    ThisWorkbook.Activate
    Sheet1.Range("B2").Formula = "='[" & other.Name & "]" & other.Sheets(1).Name & "'!A1+1"
    Application.EnableEvents = True
    other.Sheets(1).Range("A1").Value = 4
    Note "- entered " & Sheet1.Range("B2").Value
    Application.EnableEvents = False
    other.Close False
    ReadFromOther = Noted()
End Function

Public Function ContentsReadCleared() As String
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1").Value = 4
    Sheet1.Range("B2").Formula = "=A1+1"
    Application.EnableEvents = True
    Sheet1.Range("A1").ClearContents
    Note "- cleared"
    Sheet1.Range("A2").Value = 4
    Note "- entered"
    Sheet1.Range("A2").Cut Sheet1.Range("A1")
    ContentsReadCleared = Noted()
End Function

' What the sheet itself hears, and the application of the calculation, in one line.
Private Function Brief() As String
    Dim one As Variant
    For Each one In Split(notes, vbLf)
        If Left$(one, 6) = "sheet " Then Brief = Brief & Mid$(one, 7) & "; "
        If one = "app AfterCalculate" Then Brief = Brief & "after; "
    Next
    notes = ""
End Function

' Numbers above a formula that reads them.
Private Sub BeginRead()
    Begin
    Application.EnableEvents = False
    Sheet1.Range("A1:A4").Value = [{3;1;2;2}]
    Sheet1.Range("C9").Formula = "=SUM(A1:A8)"
    Application.EnableEvents = True
    notes = ""
End Sub

Public Function CommandsOnReadCells() As String
    Dim said As String
    BeginRead
    Sheet1.Range("A1").Clear
    said = said & "clear: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1").ClearFormats
    said = said & "clear formats: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1").Insert xlShiftDown
    said = said & "insert: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1").Delete xlShiftUp
    said = said & "delete: " & Brief() & vbLf
    BeginRead
    Sheet1.Rows(1).Delete
    said = said & "delete row: " & Brief() & vbLf
    BeginRead
    Sheet1.Rows(2).Insert
    said = said & "insert row: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A3").FillDown
    said = said & "fill down: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A2").AutoFill Sheet1.Range("A1:A4")
    said = said & "autofill: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A4").Replace 2, 5
    said = said & "replace: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1").Copy Sheet1.Range("A3")
    said = said & "copy: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A4").Sort Sheet1.Range("A1"), xlAscending, Header:=xlNo
    said = said & "sort: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A4").RemoveDuplicates 1, xlNo
    said = said & "remove duplicates: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A2").Merge
    said = said & "merge: " & Brief() & vbLf
    CommandsOnReadCells = said
End Function

Public Function MoreCommandsOnReadCells() As String
    Dim said As String
    BeginRead
    Sheet1.Range("A2").FormulaArray = "=7"
    said = said & "array: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A2").Formula = "=7"
    said = said & "formula: " & Brief() & vbLf
    BeginRead
    Sheet1.Rows(1).Hidden = True
    said = said & "hide: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("A1:A4").AutoFilter 1, 2
    said = said & "filter: " & Brief() & vbLf
    Sheet1.AutoFilterMode = False
    said = said & "filter off: " & Brief() & vbLf
    BeginRead
    Sheet1.Names.Add "there", "=Sheet1!$A$1"
    said = said & "name: " & Brief() & vbLf
    Sheet1.Range("C10").Formula = "=there"
    said = said & "read name: " & Brief() & vbLf
    Sheet1.Names("there").RefersTo = "=Sheet1!$A$2"
    said = said & "name led elsewhere: " & Brief() & vbLf
    Sheet1.Names("there").Delete
    said = said & "name gone: " & Brief() & vbLf
    BeginRead
    Sheet1.Range("C9").GoalSeek 10, Sheet1.Range("A2")
    said = said & "goal: " & Brief() & vbLf
    MoreCommandsOnReadCells = said
End Function

Public Function CalculatedFromAnotherSheet() As String
    Dim other As Worksheet, third As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    Set third = Worksheets.Add(Before:=Sheet1)
    other.Name = "Second made"
    third.Name = "Third made"
    other.Range("A1").Formula = "=Sheet1!A1+1"
    third.Range("A1").Formula = "='Second made'!A1+1"
    Sheet1.Range("B1").Formula = "='Third made'!A1+1"
    third.Activate
    named = True
    Application.EnableEvents = True
    Sheet1.Range("A1").Value = 4
    Note "- entered"
    other.Range("A1").Formula = "=Sheet1!A1+2"
    Note "- in the middle"
    Application.CalculateFull
    named = False
    CalculatedFromAnotherSheet = Noted()
End Function

Public Function SheetsAddedAfter() As String
    Begin
    Worksheets.Add After:=Sheet1, Count:=3
    SheetsAddedAfter = Noted() & ActiveSheet.Index & Sheet1.Index
End Function

Public Function HiddenSheetActivated() As String
    Dim other As Worksheet
    Begin
    Application.EnableEvents = False
    Set other = Worksheets.Add(After:=Sheet1)
    other.Visible = xlSheetHidden
    Application.EnableEvents = True
    other.Activate
    Note "- activated " & ActiveSheet.Index
    Sheet1.Activate
    HiddenSheetActivated = Noted() & ActiveSheet.Index
End Function
