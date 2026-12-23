' The application: its settings, its functions, what it says of itself.
'== Module1
Option Explicit

Public Function Itself() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.Name: P r
    r = Empty: r = Application.Value: P r
    r = Empty: r = Application.Version: P r
    r = Empty: r = Val(Application.Version): P r
    r = Empty: r = Application.PathSeparator: P r
    r = Empty: r = Application.DecimalSeparator: P r
    r = Empty: r = Application.ThousandsSeparator: P r
    r = Empty: r = Application.UseSystemSeparators: P r
    r = Empty: r = Application.CanPlaySounds: P r
    r = Empty: r = Application.CanRecordSounds: P r
    r = Empty: r = Application.MouseAvailable: P r
    r = Empty: r = Application.MathCoprocessorAvailable: P r
    r = Empty: r = Application.WindowsForPens: P r
    r = Empty: r = Application.Ready: P r
    r = Empty: r = Application.Quitting: P r
    r = Empty: r = Application.IsSandboxed: P r
    r = Empty: r = Application.ActiveEncryptionSession: P r
    r = Empty: r = Application.ArbitraryXMLSupportAvailable: P r
    r = Empty: r = Application.MaxSupportedCompatibilityVersion: P r
    r = Empty: r = Application.DDEAppReturnCode: P r
    r = Empty: r = Application.RecordRelative: P r
    r = Empty: r = Application.CalculationState: P r
    r = Empty: r = Application.CustomListCount: P r
    r = Empty: r = Left(Application.OperatingSystem, 7): P r
    r = Empty: r = Application.UILanguage: P r
    r = Empty: r = TypeName(Application.Hwnd): P r
    r = Empty: r = TypeName(Application.Hinstance): P r
    r = Empty: r = TypeName(Application.HinstancePtr): P r
    r = Empty: r = TypeName(Application.UsableWidth): P r
    r = Empty: r = TypeName(Application.Left): P r
    r = Empty: r = Application.Build > 10000: P r
    r = Empty: r = Application.CalculationVersion > 190000: P r
    r = Empty: r = Application.MemoryFree: P r
    r = Empty: r = Application.MemoryTotal: P r
    r = Empty: r = Application.MemoryUsed: P r
    Itself = Done()
End Function

Public Function Settings() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.Calculation: P r
    r = Empty: r = Application.CalculateBeforeSave: P r
    r = Empty: r = Application.Iteration: P r
    r = Empty: r = Application.MaxIterations: P r
    r = Empty: r = Application.MaxChange: P r
    r = Empty: r = Application.CalculationInterruptKey: P r
    r = Empty: r = Application.ReferenceStyle: P r
    r = Empty: r = Application.ScreenUpdating: P r
    r = Empty: r = Application.DisplayAlerts: P r
    r = Empty: r = Application.EnableEvents: P r
    r = Empty: r = Application.Interactive: P r
    r = Empty: r = Application.Cursor: P r
    r = Empty: r = Application.StatusBar: P r
    r = Empty: r = Application.DisplayStatusBar: P r
    r = Empty: r = Application.CutCopyMode: P r
    r = Empty: r = Application.EnableCancelKey: P r
    r = Empty: r = Application.UserControl: P r
    r = Empty: r = Application.DataEntryMode: P r
    r = Empty: r = Application.FixedDecimal: P r
    r = Empty: r = Application.FixedDecimalPlaces: P r
    r = Empty: r = Application.DisplayFullScreen: P r
    r = Empty: r = Application.SheetsInNewWorkbook: P r
    r = Empty: r = Application.StandardFontSize: P r
    r = Empty: r = Application.DefaultSaveFormat: P r
    r = Empty: r = Application.AutomationSecurity: P r
    r = Empty: r = Application.FeatureInstall: P r
    r = Empty: r = Application.PrintCommunication: P r
    r = Empty: r = Application.EnableSound: P r
    r = Empty: r = Application.EnableAnimations: P r
    r = Empty: r = Application.EnableMacroAnimations: P r
    r = Empty: r = Application.DisplayExcel4Menus: P r
    r = Empty: r = Application.IgnoreRemoteRequests: P r
    r = Empty: r = Application.ODBCTimeout: P r
    r = Empty: r = Application.DeferAsyncQueries: P r
    r = Empty: r = Application.DisplayClipboardWindow: P r
    r = Empty: r = Application.ControlCharacters: P r
    r = Empty: r = Application.CursorMovement: P r
    r = Empty: r = Application.DefaultSheetDirection: P r
    r = Empty: r = Application.ShowWindowsInTaskbar: P r
    r = Empty: r = Application.LargeOperationCellThousandCount: P r
    r = Empty: r = Application.EnableLargeOperationAlert: P r
    r = Empty: r = Application.OnWindow: P r
    r = Empty: r = Application.OnCalculate: P r
    r = Empty: r = Application.OnData: P r
    r = Empty: r = Application.OnDoubleClick: P r
    r = Empty: r = Application.OnEntry: P r
    r = Empty: r = Application.OnSheetActivate: P r
    r = Empty: r = Application.OnSheetDeactivate: P r
    r = Empty: r = Application.TransitionMenuKey: P r
    r = Empty: r = Application.TransitionMenuKeyAction: P r
    r = Empty: r = Application.TransitionNavigKeys: P r
    r = Empty: r = Application.WarnOnFunctionNameConflict: P r
    r = Empty: r = Application.DisplayDocumentInformationPanel: P r
    r = Empty: r = Application.DisplayDocumentActionTaskPane: P r
    r = Empty: r = Application.FileValidation: P r
    r = Empty: r = Application.FileValidationPivot: P r
    r = Empty: r = Application.MergeInstances: P r
    r = Empty: r = Application.SaveISO8601Dates: P r
    r = Empty: r = Application.FormatStaleValues: P r
    r = Empty: r = Application.UseClusterConnector: P r
    r = Empty: r = Application.ClusterConnector: P r
    r = Empty: r = Application.HighQualityModeForGraphics: P r
    r = Empty: r = Application.MapPaperSize: P r
    r = Empty: r = Application.MeasurementUnit: P r
    r = Empty: r = Application.GenerateTableRefs: P r
    r = Empty: r = Application.GenerateGetPivotData: P r
    r = Empty: r = Application.FormulaBarHeight: P r
    r = Empty: r = Application.ShowDevTools: P r
    r = Empty: r = Application.ColorButtons: P r
    r = Empty: r = Application.LargeButtons: P r
    r = Empty: r = Application.EnableTipWizard: P r
    r = Empty: r = Application.DisplayInfoWindow: P r
    Settings = Done()
End Function

Public Function SettingsAsUsersHaveThem() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.AlertBeforeOverwriting: P r
    r = Empty: r = Application.AskToUpdateLinks: P r
    r = Empty: r = Application.AutoFormatAsYouTypeReplaceHyperlinks: P r
    r = Empty: r = Application.AutoPercentEntry: P r
    r = Empty: r = Application.CellDragAndDrop: P r
    r = Empty: r = Application.ChartDataPointTrack: P r
    r = Empty: r = Application.CommandUnderlines: P r
    r = Empty: r = Application.ConstrainNumeric: P r
    r = Empty: r = Application.CopyObjectsWithCells: P r
    r = Empty: r = Application.DisplayCommentIndicator: P r
    r = Empty: r = Application.DisplayFormulaAutoComplete: P r
    r = Empty: r = Application.DisplayFormulaBar: P r
    r = Empty: r = Application.DisplayFunctionToolTips: P r
    r = Empty: r = Application.DisplayInsertOptions: P r
    r = Empty: r = Application.DisplayNoteIndicator: P r
    r = Empty: r = Application.DisplayPasteOptions: P r
    r = Empty: r = Application.DisplayRecentFiles: P r
    r = Empty: r = Application.DisplayScrollBars: P r
    r = Empty: r = Application.EditDirectlyInCell: P r
    r = Empty: r = Application.EnableAutoComplete: P r
    r = Empty: r = Application.EnableCheckFileExtensions: P r
    r = Empty: r = Application.EnableLivePreview: P r
    r = Empty: r = Application.ExtendList: P r
    r = Empty: r = Application.FlashFill: P r
    r = Empty: r = Application.FlashFillMode: P r
    r = Empty: r = Application.MoveAfterReturn: P r
    r = Empty: r = Application.MoveAfterReturnDirection: P r
    r = Empty: r = Application.PivotTableSelection: P r
    r = Empty: r = Application.PromptForSummaryInfo: P r
    r = Empty: r = Application.RollZoom: P r
    r = Empty: r = Application.ShowChartTipNames: P r
    r = Empty: r = Application.ShowChartTipValues: P r
    r = Empty: r = Application.ShowConvertToDataType: P r
    r = Empty: r = Application.ShowMenuFloaties: P r
    r = Empty: r = Application.ShowQuickAnalysis: P r
    r = Empty: r = Application.ShowSelectionFloaties: P r
    r = Empty: r = Application.ShowStartupDialog: P r
    r = Empty: r = Application.ShowToolTips: P r
    r = Empty: r = Application.AlwaysUseClearType: P r
    r = Empty: r = Application.TruncateLargeNumbers: P r
    r = Empty: r = Application.TruncateLeadingZeros: P r
    r = Empty: r = Application.ConvertNumbersWithECharacter: P r
    r = Empty: r = Application.CSVDisplayNumberConversionWarning: P r
    r = Empty: r = Application.CSVKeepColumnAsTextIfMultipleEntriesAreText: P r
    SettingsAsUsersHaveThem = Done()
End Function

Public Function SettingsChanged() As String
    Dim r As Variant
    On Error Resume Next
    Application.StatusBar = "Busy": P 0
    r = Empty: r = Application.StatusBar: P r
    Application.StatusBar = 5: P 0
    r = Empty: r = Application.StatusBar: P r
    Application.StatusBar = "": P 0
    r = Empty: r = Application.StatusBar: P r
    Application.StatusBar = True: P 0
    r = Empty: r = Application.StatusBar: P r
    Application.StatusBar = False: P 0
    r = Empty: r = Application.StatusBar: P r
    Application.Cursor = xlWait: P 0
    r = Empty: r = Application.Cursor: P r
    Application.Cursor = 77: P 0
    r = Empty: r = Application.Cursor: P r
    Application.Cursor = xlDefault: P 0
    Application.ScreenUpdating = False: P 0
    r = Empty: r = Application.ScreenUpdating: P r
    Application.ScreenUpdating = 2: P 0
    r = Empty: r = Application.ScreenUpdating: P r
    Application.ScreenUpdating = "x": P 0
    Application.DisplayAlerts = False: P 0
    r = Empty: r = Application.DisplayAlerts: P r
    Application.Calculation = xlCalculationManual: P 0
    r = Empty: r = Application.Calculation: P r
    Application.Calculation = xlCalculationSemiautomatic: P 0
    r = Empty: r = Application.Calculation: P r
    Application.Calculation = 5: P 0
    r = Empty: r = Application.Calculation: P r
    Application.Calculation = xlCalculationAutomatic: P 0
    Application.CutCopyMode = False: P 0
    r = Empty: r = Application.CutCopyMode: P r
    Application.CutCopyMode = xlCopy: P 0
    r = Empty: r = Application.CutCopyMode: P r
    Application.EnableCancelKey = xlDisabled: P 0
    r = Empty: r = Application.EnableCancelKey: P r
    Application.EnableCancelKey = xlInterrupt: P 0
    Application.Caption = "Test": P 0
    r = Empty: r = Application.Caption: P r
    Application.Caption = Empty: P 0
    r = Empty: r = Application.Name: P r
    Application.MaxIterations = 50: P 0
    r = Empty: r = Application.MaxIterations: P r
    Application.MaxIterations = 0: P 0
    r = Empty: r = Application.MaxIterations: P r
    Application.MaxIterations = 100: P 0
    Application.MaxChange = 0.5: P 0
    r = Empty: r = Application.MaxChange: P r
    Application.MaxChange = -1: P 0
    r = Empty: r = Application.MaxChange: P r
    Application.MaxChange = 0.001: P 0
    Application.Iteration = True: P 0
    r = Empty: r = Application.Iteration: P r
    r = Empty: r = ThisWorkbook.ForceFullCalculation: P r
    Application.Iteration = False: P 0
    Application.PrintCommunication = False: P 0
    r = Empty: r = Application.PrintCommunication: P r
    Application.PrintCommunication = True: P 0
    Application.Interactive = True: P 0
    SettingsChanged = Done()
End Function

Public Function LeftFalse() As String
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.StatusBar = "left"
    Application.Cursor = xlWait
    LeftFalse = "set"
End Function

Public Function WhatStayed() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.ScreenUpdating: P r
    r = Empty: r = Application.EnableEvents: P r
    r = Empty: r = Application.StatusBar: P r
    r = Empty: r = Application.Cursor: P r
    Application.Cursor = xlDefault
    Application.StatusBar = False
    WhatStayed = Done()
End Function

Public Function Measures() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.CentimetersToPoints(1): P r
    r = Empty: r = Application.CentimetersToPoints(2.54): P r
    r = Empty: r = Application.InchesToPoints(1): P r
    r = Empty: r = Application.InchesToPoints(0.5): P r
    r = Empty: r = Application.InchesToPoints(-1): P r
    r = Empty: r = Application.CentimetersToPoints("x"): P r
    Measures = Done()
End Function

Public Function InternationalSettings() As String
    Dim r As Variant
    On Error Resume Next
    Dim i As Integer
    For i = 1 To 50
        r = Empty: r = Application.International(i): P i & " " & Show(r)
    Next
    r = Empty: r = Application.International(0): P r
    r = Empty: r = Application.International(1)(1): P r
    r = Empty: r = UBound(Application.International): P r
    r = Empty: r = LBound(Application.International): P r
    InternationalSettings = Done()
End Function

Public Function CustomLists() As String
    Dim r As Variant
    On Error Resume Next
    Dim i As Integer, v As Variant
    r = Empty: r = Application.CustomListCount: P r
    For i = 1 To 4
        v = Application.GetCustomListContents(i)
        P LBound(v) & "-" & UBound(v) & " " & v(LBound(v)) & " " & v(UBound(v))
    Next
    r = Empty: r = Application.GetCustomListContents(0): P r
    r = Empty: r = Application.GetCustomListContents(99): P r
    r = Empty: r = Application.GetCustomListNum(Array("Mo", "Di", "Mi", "Do", "Fr", "Sa", "So")): P r
    r = Empty: r = Application.GetCustomListNum(Array("a", "b")): P r
    r = Empty: r = Application.GetCustomListNum(Array("mo", "di", "mi", "do", "fr", "sa", "so")): P r
    CustomLists = Done()
End Function

Public Function Intersected() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Intersect(Range("A1:C3"), Range("B2:D4")).Address: P r
    r = Empty: r = Intersect(Range("A1:C3"), Range("E5")) Is Nothing: P r
    r = Empty: r = Intersect(Range("A1:C3,E1:F3"), Range("B2:E2")).Address: P r
    r = Empty: r = Intersect(Range("A:A"), Range("2:3")).Address: P r
    r = Empty: r = Intersect(Range("A1:C3"), Range("B2:D4"), Range("C3:E5")).Address: P r
    r = Empty: r = Intersect(Range("A1"), Nothing) Is Nothing: P r
    r = Empty: r = Intersect(Columns(2), Range("A1:C3")).Address: P r
    r = Empty: r = Intersect(Range("A1:A3,A2:A5"), Range("A:A")).Address: P r
    r = Empty: r = Application.Intersect(Range("A1:B5"), Range("B2:B9")).Count: P r
    r = Empty: r = Intersect(Range("A1:C3"), Range("B1:B9,C1:C2")).Address: P r
    Intersected = Done()
End Function

Public Function United() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Union(Range("A1"), Range("B2")).Address: P r
    r = Empty: r = Union(Range("A1"), Range("A2")).Address: P r
    r = Empty: r = Union(Range("A1:A3"), Range("B1:B3")).Address: P r
    r = Empty: r = Union(Range("A1:B2"), Range("B2:C3")).Address: P r
    r = Empty: r = Union(Range("A1:B2"), Range("A1")).Address: P r
    r = Empty: r = Union(Range("A1:B2"), Range("A1:B2")).Address: P r
    r = Empty: r = Union(Range("A1"), Range("A3"), Range("A2")).Address: P r
    r = Empty: r = Union(Range("C1"), Range("B1"), Range("A1")).Address: P r
    r = Empty: r = Union(Range("A1:C1"), Range("A2:C2"), Range("A3:B3")).Address: P r
    r = Empty: r = Union(Range("A1"), Range("B2")).Areas.Count: P r
    r = Empty: r = Union(Range("A1"), Nothing).Address: P r
    r = Empty: r = Union(Range("1:1"), Range("A:A")).Address: P r
    r = Empty: r = Union(Range("A1:A5"), Range("A3:A9")).Address: P r
    r = Empty: r = Union(Range("A1,C1"), Range("B1")).Address: P r
    r = Empty: r = Union(Range("B2:C3"), Range("A1:D4")).Address: P r
    r = Empty: r = Union(Range("A1:B1"), Range("C1:C2")).Address: P r
    United = Done()
End Function

Public Function Evaluated() As String
    Dim r As Variant
    On Error Resume Next
    Sheet1.Range("A1").Value = 2
    Sheet1.Range("A2").Value = 3
    r = Empty: r = Evaluate("A1+A2"): P r
    r = Empty: r = Evaluate("=A1+A2"): P r
    Set r = Nothing: Set r = Evaluate("A1"): P r
    r = Empty: r = Evaluate("A1").Address: P r
    r = Empty: r = Evaluate("SUM(A1:A2)"): P r
    r = Empty: r = Evaluate("SUM(A1:A2"): P r
    r = Empty: r = Evaluate("nothing"): P r
    r = Empty: r = Evaluate("1/0"): P r
    r = Empty: r = Evaluate("""x""&A1"): P r
    r = Empty: r = Evaluate("{1,2,3}"): P r
    r = Empty: r = UBound(Evaluate("{1,2;3,4}"), 2): P r
    r = Empty: r = Evaluate("A1:A2*2")(2, 1): P r
    r = Empty: r = Evaluate("TRUE"): P r
    r = Empty: r = Evaluate(""): P r
    r = Empty: r = Evaluate(" A1 "): P r
    r = Empty: r = Evaluate("Sheet1!A2"): P r
    r = Empty: r = Evaluate("SUMPRODUCT((A1:A2>1)*A1:A2)"): P r
    r = Empty: r = Evaluate("A1:A2").Count: P r
    r = Empty: r = Evaluate("A1,B2").Address: P r
    r = Empty: r = [A1+A2]: P r
    r = Empty: r = [A1].Value: P r
    r = Empty: r = [SUM(A1:A2)]: P r
    r = Empty: r = [Sheet1!A2].Value: P r
    r = Empty: r = Sheet1.Evaluate("A2").Value: P r
    r = Empty: r = Sheet1.[A2].Value: P r
    r = Empty: r = Application.Evaluate("A2").Value: P r
    r = Empty: r = Evaluate("INDEX(A1:A2,2)"): P r
    r = Empty: r = Evaluate(5): P r
    r = Empty: r = Evaluate("5"): P r
    r = Empty: r = Evaluate("R1C1"): P r
    r = Empty: r = Evaluate("ROW(A1:A3)")(3, 1): P r
    r = Empty: r = Evaluate("SUMME(A1:A2)"): P r
    r = Empty: r = Evaluate("1,5"): P r
    r = Empty: r = Evaluate("1;5"): P r
    r = Empty: r = Evaluate("DATE(2020,1,2)"): P r
    r = Empty: r = Evaluate("A1=2"): P r
    r = Empty: r = Evaluate("IF(A1=2,""yes"",""no"")"): P r
    r = Empty: r = Evaluate(String(300, "1")): P r
    Sheet1.Cells.Clear
    Evaluated = Done()
End Function

Public Function Converted() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.ConvertFormula("=A1+$B$2", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=A1+$B$2", xlA1, xlR1C1, , Range("B2")): P r
    r = Empty: r = Application.ConvertFormula("=R1C1+RC[1]", xlR1C1, xlA1, , Range("C3")): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlA1, xlAbsolute): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlA1, xlAbsRowRelColumn): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlA1, xlRelRowAbsColumn): P r
    r = Empty: r = Application.ConvertFormula("=$A$1", xlA1, xlA1, xlRelative): P r
    r = Empty: r = Application.ConvertFormula("=SUM(A1:B2)", xlA1, xlR1C1, xlRelative, Range("C3")): P r
    r = Empty: r = Application.ConvertFormula("A1", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=SUM(A1:", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("A1:B3", xlA1, xlR1C1, xlRelative): P r
    r = Empty: r = Application.ConvertFormula("=Sheet1!A1*2", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=R[-1]C", xlR1C1, xlA1, , Range("A1")): P r
    Converted = Done()
End Function

Public Function Worked() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.Sum(1, 2): P r
    r = Empty: r = Application.VLookup("x", Range("A1:B3"), 2, False): P r
    r = Empty: r = IsError(Application.Match("x", Range("A1:B3"), 0)): P r
    r = Empty: r = Application.Match("x", Range("A1:A3"), 0) = CVErr(xlErrNA): P r
    r = Empty: r = Application.Index(Array(1, 2, 3), 2): P r
    r = Empty: r = Application.Transpose(Array(1, 2, 3))(2, 1): P r
    r = Empty: r = Application.Round(2.5, 0): P r
    r = Empty: r = Application.Large(Array(3, 1, 2), 2): P r
    r = Empty: r = Application.IfError(CVErr(xlErrNA), 5): P r
    r = Empty: r = Application.Text(0.5, "0%"): P r
    r = Empty: r = Application.CountIf(Range("A1:A3"), ">0"): P r
    r = Empty: r = Application.Power("x", 2): P r
    r = Empty: r = Application.Search("b", "abc"): P r
    r = Empty: r = Application.Find("z", "abc"): P r
    r = Empty: r = TypeName(Application.WorksheetFunction): P r
    r = Empty: r = Application.Substitute("abab", "a", "x"): P r
    r = Empty: r = Application.Trim("  a   b "): P r
    r = Empty: r = Application.Proper("the name"): P r
    r = Empty: r = Application.IsText("x"): P r
    r = Empty: r = Application.Vlookup(1, Array(1, 2), 1): P r
    Worked = Done()
End Function

Public Function Adds(ByVal a As Double, Optional ByVal b As Double = 10) As Double
    Adds = a + b
End Function

Public Sub Doubles(a As Variant)
    a = a * 2
End Sub

Private Function Hidden() As String
    Hidden = "hidden"
End Function

Public Function Called() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    r = Empty: r = Application.Run("Adds", 1, 2): P r
    r = Empty: r = Application.Run("Adds", 1): P r
    r = Empty: r = Application.Run("Module1.Adds", 1): P r
    r = Empty: r = Application.Run("Questions.xlsm!Adds", 3): P r
    r = Empty: r = Application.Run("'Questions.xlsm'!Module1.Adds", 3): P r
    r = Empty: r = Application.Run("adds", "4"): P r
    r = Empty: r = Application.Run("Adds", "x"): P r
    r = Empty: r = Application.Run("Adds"): P r
    r = Empty: r = Application.Run("Adds", 1, 2, 3): P r
    r = Empty: r = Application.Run("Nothing"): P r
    r = Empty: r = Application.Run("Module2.Adds", 1): P r
    r = Empty: r = Application.Run("Other.xlsm!Adds", 1): P r
    r = Empty: r = Application.Run("Hidden"): P r
    v = 4
    r = Empty: r = Application.Run("Doubles", v): P r
    P v
    r = Empty: r = Application.Run(5): P r
    r = Empty: r = Application.Run("Adds", 1, , 3): P r
    r = Empty: r = Application.Run("Sheet1.OfSheet", 3): P r
    r = Empty: r = Application.Run("ThisWorkbook.OfBook", 3): P r
    Called = Done()
End Function

Public Function Callers() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.Caller: P r
    r = Empty: r = TypeName(Application.Caller): P r
    r = Empty: r = Application.ThisCell.Address: P r
    r = Empty: r = TypeName(Application.ThisWorkbook): P r
    Callers = Done()
End Function

Public Function Waited() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.Wait(Now): P r
    r = Empty: r = Application.Wait("x"): P r
    Application.Volatile: P 0
    Application.Volatile False: P 0
    Application.Calculate: P 0
    Application.CalculateFull: P 0
    Application.CalculateFullRebuild: P 0
    Application.CalculateUntilAsyncQueriesDone: P 0
    Application.CheckAbort: P 0
    Application.Repeat: P 0
    Application.Undo: P 0
    Application.OnUndo "Undo it", "Adds": P 0
    Application.OnRepeat "Repeat it", "Adds": P 0
    Application.OnKey "^+t", "Adds": P 0
    Application.OnKey "^+t": P 0
    Application.OnKey "nonsense", "Adds": P 0
    Application.OnKey "{F12}", "": P 0
    Application.OnKey "{F12}": P 0
    Application.OnKey "{NOKEY}", "Adds": P 0
    r = Empty: r = Application.GetPhonetic("x"): P r
    r = Empty: r = Application.CalculationState: P r
    r = Empty: r = Application.RegisterXLL("nothing.xll"): P r
    Waited = Done()
End Function

'== Sheet1
Public Function OfSheet(ByVal x As Double) As Double
    OfSheet = x * 2
End Function
'== ThisWorkbook
Public Function OfBook(ByVal x As Double) As Double
    OfBook = x * 3
End Function
