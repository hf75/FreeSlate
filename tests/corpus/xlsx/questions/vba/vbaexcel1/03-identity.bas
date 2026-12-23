' What objects of Excel are: their types, which are the same, what stands behind them, what they give without a member.
'== Module1
Option Explicit

Private Sub Same(ByVal a As Object, ByVal b As Object)
    P a Is b
End Sub

Public Function TheSame() As String
    On Error Resume Next
    Same Application, Application
    Same ThisWorkbook, ActiveWorkbook
    Same ThisWorkbook, Workbooks(ThisWorkbook.Name)
    Same ActiveSheet, Sheets(1)
    Same Sheet1, Worksheets("Sheet1")
    Same Sheets, Sheets
    Same Worksheets, Worksheets
    Same Workbooks, Workbooks
    Same ActiveSheet, Sheet1
    Same Range("A1"), Range("A1")
    Same ActiveCell, ActiveCell
    Same ActiveWindow, Windows(1)
    Same ActiveWindow, ThisWorkbook.Windows(1)
    Same Windows, Windows
    Same Names, ThisWorkbook.Names
    Same WorksheetFunction, Application.WorksheetFunction
    Same Range("A1").Font, Range("A1").Font
    Same Range("A1").Interior, Range("A1").Interior
    Same Sheet1.PageSetup, Sheet1.PageSetup
    Same Sheet1.Shapes, Sheet1.Shapes
    Same Sheet1.Parent, ThisWorkbook
    Same Range("A1").Parent, Sheet1
    Same ThisWorkbook.Parent, Application
    Same Application.Parent, Application
    Same Application.Application, Application
    Same Range("B2").Application, Application
    Same Application.AutoCorrect, Application.AutoCorrect
    Same Application.CommandBars, Application.CommandBars
    Same ActiveWindow.ActivePane, ActiveWindow.Panes(1)
    Same ThisWorkbook.BuiltinDocumentProperties, ThisWorkbook.BuiltinDocumentProperties
    Same Application.ErrorCheckingOptions, Application.ErrorCheckingOptions
    TheSame = Done()
End Function

Public Function Types() As String
    On Error Resume Next
    P TypeName(Application)
    P TypeName(ThisWorkbook)
    P TypeName(ActiveSheet)
    P TypeName(Sheets)
    P TypeName(Worksheets)
    P TypeName(Charts)
    P TypeName(Workbooks)
    P TypeName(Windows)
    P TypeName(ActiveWindow)
    P TypeName(ActiveWindow.ActivePane)
    P TypeName(ActiveWindow.Panes)
    P TypeName(ActiveWindow.SelectedSheets)
    P TypeName(ActiveWindow.SheetViews)
    P TypeName(ActiveWindow.ActiveSheetView)
    P TypeName(ActiveWindow.ActiveChart)
    P TypeName(Names)
    P TypeName(Range("A1"))
    P TypeName(Selection)
    P TypeName(ActiveCell)
    P TypeName(ActiveChart)
    P TypeName(WorksheetFunction)
    P TypeName(Range("A1:B2").Areas)
    P TypeName(Range("A1").Font)
    P TypeName(Range("A1").Interior)
    P TypeName(Range("A1").Borders)
    P TypeName(Range("A1").Borders(xlEdgeTop))
    P TypeName(Range("A1").Characters)
    P TypeName(Range("A1").Validation)
    P TypeName(Range("A1").FormatConditions)
    P TypeName(Range("A1").Style)
    P TypeName(Range("A1").Hyperlinks)
    P TypeName(Range("A1").Comment)
    P TypeName(Range("A1").ListObject)
    P TypeName(Range("A1").Errors)
    P TypeName(Range("A1").DisplayFormat)
    P TypeName(Range("A1").SparklineGroups)
    P TypeName(ThisWorkbook.Styles)
    P TypeName(Sheet1.PageSetup)
    P TypeName(Sheet1.Shapes)
    P TypeName(Sheet1.ChartObjects)
    P TypeName(Sheet1.ListObjects)
    P TypeName(Sheet1.PivotTables)
    P TypeName(Sheet1.Comments)
    P TypeName(Sheet1.CommentsThreaded)
    P TypeName(Sheet1.Outline)
    P TypeName(Sheet1.Sort)
    P TypeName(Sheet1.AutoFilter)
    P TypeName(Sheet1.Protection)
    P TypeName(Sheet1.CustomProperties)
    P TypeName(Sheet1.Names)
    P TypeName(Sheet1.HPageBreaks)
    P TypeName(Sheet1.Tab)
    P TypeName(Sheet1.QueryTables)
    P TypeName(Sheet1.OLEObjects)
    P TypeName(Sheet1.Scenarios)
    P TypeName(Sheet1.Hyperlinks)
    P TypeName(Sheet1.Buttons)
    P TypeName(Sheet1.DrawingObjects)
    P TypeName(Sheet1.NamedSheetViews)
    P TypeName(ThisWorkbook.BuiltinDocumentProperties)
    P TypeName(ThisWorkbook.BuiltinDocumentProperties(1))
    P TypeName(ThisWorkbook.CustomDocumentProperties)
    P TypeName(ThisWorkbook.CustomViews)
    P TypeName(ThisWorkbook.Theme)
    P TypeName(ThisWorkbook.Connections)
    P TypeName(ThisWorkbook.TableStyles)
    P TypeName(ThisWorkbook.SlicerCaches)
    P TypeName(ThisWorkbook.PivotCaches)
    P TypeName(ThisWorkbook.WebOptions)
    P TypeName(ThisWorkbook.PublishObjects)
    P TypeName(ThisWorkbook.XmlMaps)
    P TypeName(ThisWorkbook.XmlNamespaces)
    P TypeName(ThisWorkbook.IconSets)
    P TypeName(ThisWorkbook.CustomXMLParts)
    P TypeName(ThisWorkbook.Model)
    P TypeName(ThisWorkbook.Queries)
    P TypeName(ThisWorkbook.Windows)
    P TypeName(ThisWorkbook.ServerViewableItems)
    P TypeName(ThisWorkbook.Research)
    P TypeName(ThisWorkbook.CommandBars)
    P TypeName(ThisWorkbook.Container)
    P TypeName(ThisWorkbook.ActiveSlicer)
    P TypeName(Application.AddIns)
    P TypeName(Application.AddIns2)
    P TypeName(Application.RecentFiles)
    P TypeName(Application.AutoCorrect)
    P TypeName(Application.CommandBars)
    P TypeName(Application.CommandBars(1))
    P TypeName(Application.CommandBars(1).Controls)
    P TypeName(Application.CommandBars(1).Controls(1))
    P TypeName(Application.Dialogs)
    P TypeName(Application.Dialogs(xlDialogOpen))
    P TypeName(Application.ErrorCheckingOptions)
    P TypeName(Application.FindFormat)
    P TypeName(Application.LanguageSettings)
    P TypeName(Application.COMAddIns)
    P TypeName(Application.Watches)
    P TypeName(Application.SpellingOptions)
    P TypeName(Application.Speech)
    P TypeName(Application.RTD)
    P TypeName(Application.UsedObjects)
    P TypeName(Application.DefaultWebOptions)
    P TypeName(Application.DefaultWebOptions.Fonts)
    P TypeName(Application.AutoRecover)
    P TypeName(Application.ProtectedViewWindows)
    P TypeName(Application.ActiveProtectedViewWindow)
    P TypeName(Application.FileDialog(msoFileDialogOpen))
    P TypeName(Application.FileDialog(msoFileDialogOpen).Filters)
    P TypeName(Application.FileDialog(msoFileDialogOpen).SelectedItems)
    P TypeName(Application.ODBCErrors)
    P TypeName(Application.OLEDBErrors)
    P TypeName(Application.International)
    P TypeName(Application.Caller)
    P TypeName(Application.MultiThreadedCalculation)
    P TypeName(Application.FileExportConverters)
    P TypeName(Application.SmartArtLayouts)
    P TypeName(Application.QuickAnalysis)
    P TypeName(Application.NewWorkbook)
    P TypeName(Application.Assistance)
    P TypeName(Application.DefaultPivotTableLayoutOptions)
    P TypeName(Application.PreviousSelections)
    P TypeName(Application.ClipboardFormats)
    P TypeName(Application.FileConverters)
    P TypeName(Application.RegisteredFunctions)
    P TypeName(Application.SensitivityLabelPolicy)
    Types = Done()
End Function

Public Function Defaults() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application & "": P r
    r = Empty: r = CStr(ActiveSheet): P r
    r = Empty: r = ThisWorkbook & "": P r
    r = Empty: r = Range("A1") & "x": P r
    r = Empty: r = TypeName(Range("A1:B2") & "x"): P r
    r = Empty: r = Sheets.Count: P r
    r = Empty: r = Sheets(1).Name: P r
    r = Empty: r = Sheets("sheet1").Name: P r
    r = Empty: r = Sheets("Nothing").Name: P r
    r = Empty: r = Sheets(0).Name: P r
    r = Empty: r = Sheets(99).Name: P r
    r = Empty: r = Sheets(1.4).Name: P r
    r = Empty: r = Sheets("1").Name: P r
    r = Empty: r = Workbooks("nothing.xlsx").Name: P r
    r = Empty: r = Workbooks("questions.xlsm").Name: P r
    r = Empty: r = Workbooks("Questions").Name: P r
    r = Empty: r = Range("A1").Font.Color & "": P r
    r = Empty: r = Range("A1").Style & "": P r
    r = Empty: r = Application.Creator: P r
    r = Empty: r = Range("A1").Creator: P r
    r = Empty: r = Sheet1.Creator: P r
    r = Empty: r = IsObject(Range("A1")): P r
    r = Empty: r = VarType(Range("A1")): P r
    r = Empty: r = VarType(Range("A1:B2")): P r
    r = Empty: r = IsEmpty(Range("A1")): P r
    r = Empty: r = IsArray(Range("A1:B2")): P r
    r = Empty: r = IsNumeric(Range("A1")): P r
    r = Empty: r = VarType(Application): P r
    r = Empty: r = VarType(Sheet1): P r
    r = Empty: r = VarType(ThisWorkbook): P r
    r = Empty: r = VarType(ActiveWindow): P r
    Defaults = Done()
End Function

Public Function Several() As String
    Dim o As Object, s As String
    On Error Resume Next
    Set o = Sheets(Array("Sheet1"))
    P TypeName(o)
    P o.Count
    Set o = Sheets(Array(1))
    P o(1).Name
    Set o = Sheets(Array("Sheet1", "Nothing"))
    P 0
    For Each o In Worksheets
        s = s & o.Name & ","
    Next
    P s
    For Each o In Application.Sheets
        s = s & o.Name & ","
    Next
    P s
    P TypeName(Worksheets.Item("Sheet1"))
    P TypeName(Worksheets.Parent)
    P Worksheets.Parent Is ThisWorkbook
    P TypeName(Workbooks.Parent)
    P TypeName(Names.Parent)
    P TypeName(ActiveWindow.Parent)
    P TypeName(WorksheetFunction.Parent)
    P TypeName(Range("A1").Font.Parent)
    P TypeName(Sheet1.PageSetup.Parent)
    Several = Done()
End Function

Public Function Late() As String
    Dim r As Variant
    On Error Resume Next
    Dim o As Object, v As Variant
    Set o = Sheet1
    r = Empty: r = o.Nothing: P r
    o.Nothing = 1: P 0
    o.Range("A1").Nothing: P 0
    Set v = o.Range("A1")
    v.Value = 7
    r = Empty: r = v.Value2: P r
    r = Empty: r = o.Range("A1"): P r
    r = Empty: r = o.Cells(1, 1): P r
    r = Empty: r = o.Range("A1").Value + 1: P r
    v = o.Range("A1")
    P v
    v = o.Range("A1:B2")
    P TypeName(v)
    P UBound(v, 1) & UBound(v, 2)
    o.Name = "Sheet1": P 0
    r = Empty: r = o.Name(1): P r
    r = Empty: r = o.CodeName: P r
    o.CodeName = "Other": P 0
    r = Empty: r = o.Index: P r
    o.Index = 1: P 0
    r = Empty: r = o.Range("A1").Address(0, 0, 1, 0): P r
    r = Empty: r = o.Range("A1").Address(ColumnAbsolute:=False): P r
    r = Empty: r = o.Range("A1").Address(Whatever:=False): P r
    r = Empty: r = o.Range(): P r
    r = Empty: r = o.Cells(1, 2, 3): P r
    Late = Done()
End Function
