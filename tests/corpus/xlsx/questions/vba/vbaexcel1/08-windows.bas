' Windows and panes: what they show and how.
'== Module1
Option Explicit

Public Function Itself() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    P a.Caption = w.Name
    P a.Index & a.WindowNumber & a.Type & a.Visible
    P a.Parent Is w
    P w.Windows.Count & (Windows.Count >= 1)
    P a.Zoom
    P a.View
    P a.DisplayGridlines & a.DisplayHeadings & a.DisplayZeros & a.DisplayFormulas & a.DisplayOutline & a.DisplayWorkbookTabs
    P a.DisplayHorizontalScrollBar & a.DisplayVerticalScrollBar & a.DisplayRightToLeft & a.DisplayRuler & a.DisplayWhitespace
    P a.FreezePanes & a.Split
    P a.SplitRow & a.SplitColumn & a.SplitHorizontal & a.SplitVertical
    P a.ScrollRow & a.ScrollColumn
    P a.TabRatio
    P a.GridlineColor
    P a.GridlineColorIndex
    P a.EnableResize
    P a.AutoFilterDateGrouping
    P a.OnWindow
    P a.Panes.Count
    P a.ActivePane.Index
    P a.ActiveSheet.Name
    P a.ActiveCell.Address
    P a.RangeSelection.Address
    P a.Selection.Address
    P a.ActiveChart Is Nothing
    P a.VisibleRange.Cells(1, 1).Address
    P a.SelectedSheets.Count
    P a.WindowState
    P a.DisplayDataTypeIcons
    r = Empty: r = Windows(w.Name).Caption = w.Name: P r
    r = Empty: r = Windows("nothing").Caption: P r
    r = Empty: r = Windows(0).Caption: P r
    r = Empty: r = w.Windows(1).Index: P r
    r = Empty: r = w.Windows(2).Index: P r
    w.Close False
    Itself = Done()
End Function

Public Function Zoomed() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.Zoom = 75: P 0
    P a.Zoom
    a.Zoom = 9: P 0
    P a.Zoom
    a.Zoom = 401: P 0
    P a.Zoom
    a.Zoom = 400: P 0
    P a.Zoom
    a.Zoom = 100: P 0
    w.Close False
    Zoomed = Done()
End Function

Public Function Shown() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.DisplayGridlines = False: P 0
    a.DisplayHeadings = False: P 0
    a.DisplayZeros = False: P 0
    a.DisplayFormulas = True: P 0
    a.DisplayOutline = False: P 0
    P a.DisplayGridlines & a.DisplayHeadings & a.DisplayZeros & a.DisplayFormulas & a.DisplayOutline
    a.DisplayFormulas = False: P 0
    a.DisplayWorkbookTabs = False: P 0
    a.DisplayHorizontalScrollBar = False: P 0
    a.DisplayVerticalScrollBar = False: P 0
    P a.DisplayWorkbookTabs & a.DisplayHorizontalScrollBar & a.DisplayVerticalScrollBar
    w.Close False
    Shown = Done()
End Function

Public Function TabsAndColors() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.TabRatio = 0.4: P 0
    P a.TabRatio
    a.TabRatio = 2: P 0
    P a.TabRatio
    a.GridlineColor = vbRed: P 0
    P a.GridlineColor
    P a.GridlineColorIndex
    a.GridlineColorIndex = 5: P 0
    P a.GridlineColorIndex
    P a.GridlineColor
    a.GridlineColorIndex = xlAutomatic: P 0
    P a.GridlineColor
    w.Close False
    TabsAndColors = Done()
End Function

Public Function Viewed() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.View = xlPageBreakPreview: P 0
    P a.View & " " & a.Zoom
    a.View = xlPageLayoutView: P 0
    P a.View
    a.View = 7: P 0
    P a.View
    a.View = xlNormalView: P 0
    P a.View
    w.Close False
    Viewed = Done()
End Function

Public Function Named() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.Caption = "Other": P 0
    P a.Caption
    P w.Name <> "Other"
    a.Caption = "": P 0
    P a.Caption
    w.Close False
    Named = Done()
End Function

Public Function RightToLeft() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.DisplayRightToLeft = True: P 0
    P a.DisplayRightToLeft
    a.DisplayRightToLeft = False: P 0
    a.EnableResize = False: P 0
    P a.EnableResize
    w.Close False
    RightToLeft = Done()
End Function

Public Function Unseen() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.Visible = False: P 0
    P a.Visible
    P ActiveWorkbook Is w
    a.Visible = True: P 0
    P ActiveWorkbook Is w
    w.Close False
    Unseen = Done()
End Function

Public Function Scrolled() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    a.ScrollRow = 20: P 0
    P a.ScrollRow
    a.ScrollColumn = 5: P 0
    P a.ScrollColumn
    P a.VisibleRange.Cells(1, 1).Address
    a.SmallScroll Down:=3: P 0
    P a.ScrollRow
    a.SmallScroll Up:=5: P 0
    P a.ScrollRow
    a.SmallScroll ToRight:=2: P 0
    P a.ScrollColumn
    a.SmallScroll ToLeft:=100: P 0
    P a.ScrollColumn
    a.SmallScroll 2, 1: P 0
    P a.ScrollRow
    a.ScrollRow = 0: P 0
    P a.ScrollRow
    a.ScrollRow = 1048576: P 0
    P a.ScrollRow
    a.ScrollRow = 1048577: P 0
    P a.ScrollRow
    a.ScrollRow = 1: P 0
    P ActiveCell.Address
    Application.Goto Range("Z100"), True: P 0
    P a.ScrollRow & "," & a.ScrollColumn & ActiveCell.Address
    w.Close False
    Scrolled = Done()
End Function

Public Function Frozen() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    Range("C4").Select
    a.FreezePanes = True: P 0
    P a.FreezePanes & a.Split
    P a.SplitRow & a.SplitColumn
    P a.Panes.Count
    P a.ActivePane.Index
    P a.ScrollRow & a.ScrollColumn
    P a.Panes(1).ScrollRow & a.Panes(4).ScrollRow & a.Panes(4).ScrollColumn
    a.ScrollRow = 20: P 0
    P a.ScrollRow
    P a.Panes(1).ScrollRow & " " & a.Panes(4).ScrollRow
    a.FreezePanes = False: P 0
    P a.FreezePanes & a.Split & a.SplitRow & a.SplitColumn
    a.SplitRow = 2: P 0
    P a.Split & a.SplitRow & a.Panes.Count & a.FreezePanes
    a.FreezePanes = True: P 0
    P a.FreezePanes & a.SplitRow
    a.FreezePanes = False: P 0
    a.SplitColumn = 3: P 0
    a.SplitRow = 5: P 0
    P a.Panes.Count
    a.Split = False: P 0
    P a.Split & a.Panes.Count
    a.ScrollRow = 1: P 0
    Range("A1").Select
    a.FreezePanes = True: P 0
    P a.FreezePanes & (a.SplitRow > 0) & (a.SplitColumn > 0)
    a.FreezePanes = False: P 0
    Range("A3").Select
    a.FreezePanes = True: P 0
    P a.SplitRow & a.SplitColumn & a.Panes.Count
    a.FreezePanes = False: P 0
    Range("B1").Select
    a.FreezePanes = True: P 0
    P a.SplitRow & a.SplitColumn & a.Panes.Count
    r = Empty: r = a.Panes(3).Index: P r
    w.Close False
    Frozen = Done()
End Function

Public Function OfSheets() As String
    On Error Resume Next
    Dim w As Workbook, a As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    w.Sheets.Add.Name = "Other"
    Set a = ActiveWindow
    a.Zoom = 60: P 0
    a.DisplayGridlines = False: P 0
    Range("D4").Select
    w.Sheets(2).Activate
    P a.Zoom & a.DisplayGridlines & ActiveCell.Address
    w.Sheets(1).Activate
    P a.Zoom & a.DisplayGridlines & ActiveCell.Address
    P a.SheetViews.Count
    P a.SheetViews(1).DisplayGridlines & a.SheetViews(2).DisplayGridlines
    P a.SheetViews(1).Sheet.Name
    a.SheetViews(2).DisplayGridlines = False: P 0
    w.Sheets(2).Activate
    P a.DisplayGridlines
    P a.ActiveSheetView.DisplayHeadings
    P TypeName(a.SheetViews("Other"))
    w.Close False
    OfSheets = Done()
End Function

Public Function SeveralWindows() As String
    On Error Resume Next
    Dim w As Workbook, a As Window, b As Window
    Set w = Workbooks.Add(xlWBATWorksheet)
    Set a = ActiveWindow
    Set b = w.NewWindow
    P w.Windows.Count
    P Replace(a.Caption, w.Name, "book") & " " & Replace(b.Caption, w.Name, "book")
    P ActiveWindow Is b
    P a.WindowNumber & b.WindowNumber
    a.Activate: P 0
    P ActiveWindow Is a
    a.ActivateNext: P 0
    b.Close: P 0
    P w.Windows.Count
    P Replace(a.Caption, w.Name, "book")
    P Windows.Count >= 2
    Windows.Arrange xlArrangeStyleTiled: P 0
    P Windows.SyncScrollingSideBySide
    Windows.BreakSideBySide: P 0
    w.Close False
    SeveralWindows = Done()
End Function

Public Function SelectedThings() As String
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add(xlWBATWorksheet)
    Range("B2:C5").Select
    P ActiveCell.Address & Selection.Address & ActiveWindow.RangeSelection.Address
    Range("C4").Activate
    P ActiveCell.Address & Selection.Address
    Range("D9").Activate
    P ActiveCell.Address & Selection.Address
    Range("A1:B2,D4:E5").Select
    P Selection.Address & ActiveCell.Address & Selection.Areas.Count
    Range("E5").Activate
    P Selection.Address & ActiveCell.Address
    Rows(3).Select
    P Selection.Address & ActiveCell.Address
    Cells.Select
    P Selection.Address
    Range("nothing").Select: P 0
    Application.Goto Reference:="R3C2"
    P Selection.Address
    Application.Goto Reference:="Tabelle1!R7C1:R8C2"
    P Selection.Address
    Application.Goto "B7"
    P Selection.Address
    Application.Goto "nothing": P 0
    Application.Goto
    P Selection.Address
    P UBound(Application.PreviousSelections)
    P Application.PreviousSelections(1).Address
    P TypeName(Selection.Parent)
    w.Close False
    SelectedThings = Done()
End Function
