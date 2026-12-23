' What belongs to the application beside workbooks: lists, options, bars, dialogs; most of it does nothing here.
'== Module1
Option Explicit

Public Function Corrections() As String
    Dim r As Variant
    On Error Resume Next
    Dim a As AutoCorrect
    Set a = Application.AutoCorrect
    r = Empty: r = a.AutoExpandListRange: P r
    r = Empty: r = a.AutoFillFormulasInLists: P r
    r = Empty: r = a.CapitalizeNamesOfDays: P r
    r = Empty: r = a.CorrectCapsLock: P r
    r = Empty: r = a.CorrectSentenceCap: P r
    r = Empty: r = a.DisplayAutoCorrectOptions: P r
    r = Empty: r = a.ReplaceText: P r
    r = Empty: r = a.TwoInitialCapitals: P r
    r = Empty: r = UBound(a.ReplacementList) > 10: P r
    r = Empty: r = UBound(a.ReplacementList, 2): P r
    r = Empty: r = LBound(a.ReplacementList, 1): P r
    Corrections = Done()
End Function

Public Function Checking() As String
    Dim r As Variant
    On Error Resume Next
    Dim e As ErrorCheckingOptions
    Set e = Application.ErrorCheckingOptions
    r = Empty: r = e.BackgroundChecking: P r
    r = Empty: r = e.EmptyCellReferences: P r
    r = Empty: r = e.EvaluateToError: P r
    r = Empty: r = e.InconsistentFormula: P r
    r = Empty: r = e.InconsistentTableFormula: P r
    r = Empty: r = e.IndicatorColorIndex: P r
    r = Empty: r = e.ListDataValidation: P r
    r = Empty: r = e.MisleadingNumberFormats: P r
    r = Empty: r = e.NumberAsText: P r
    r = Empty: r = e.OmittedCells: P r
    r = Empty: r = e.TextDate: P r
    r = Empty: r = e.UnlockedFormulaCells: P r
    Checking = Done()
End Function

Public Function Recovery() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.AutoRecover.Enabled: P r
    r = Empty: r = Application.AutoRecover.Time: P r
    Recovery = Done()
End Function

Public Function Calculating() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.MultiThreadedCalculation.Enabled: P r
    r = Empty: r = Application.MultiThreadedCalculation.ThreadMode: P r
    r = Empty: r = Application.MultiThreadedCalculation.ThreadCount >= 1: P r
    Calculating = Done()
End Function

Public Function Spelling() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.SpellingOptions.IgnoreCaps: P r
    r = Empty: r = Application.SpellingOptions.IgnoreFileNames: P r
    r = Empty: r = Application.SpellingOptions.IgnoreMixedDigits: P r
    r = Empty: r = Application.SpellingOptions.SuggestMainOnly: P r
    r = Empty: r = Application.SpellingOptions.GermanPostReform: P r
    r = Empty: r = Application.SpellingOptions.KoreanUseAutoChangeList: P r
    r = Empty: r = Application.SpellingOptions.KoreanCombineAux: P r
    r = Empty: r = Application.SpellingOptions.KoreanProcessCompound: P r
    r = Empty: r = Application.SpellingOptions.ArabicStrictAlefHamza: P r
    r = Empty: r = Application.SpellingOptions.ArabicStrictFinalYaa: P r
    r = Empty: r = Application.SpellingOptions.ArabicStrictTaaMarboota: P r
    r = Empty: r = Application.SpellingOptions.RussianStrictE: P r
    r = Empty: r = Application.SpellingOptions.ArabicModes: P r
    r = Empty: r = Application.SpellingOptions.HebrewModes: P r
    r = Empty: r = Application.SpellingOptions.SpanishModes: P r
    r = Empty: r = Application.SpellingOptions.PortugalReform: P r
    r = Empty: r = Application.SpellingOptions.BrazilReform: P r
    Spelling = Done()
End Function

Public Function Lists() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.RecentFiles.Maximum >= 0: P r
    r = Empty: r = Application.RecentFiles(0).Name: P r
    r = Empty: r = Application.RecentFiles(9999).Name: P r
    r = Empty: r = Application.Watches.Count: P r
    r = Empty: r = TypeName(Application.Watches.Add(Range("A1"))): P r
    r = Empty: r = Application.Watches.Count: P r
    r = Empty: r = Application.Watches(1).Source.Address: P r
    r = Empty: r = TypeName(Application.Watches(1).Source): P r
    r = Empty: r = Application.Watches.Item(1).Source.Address: P r
    Application.Watches.Add Range("A1"): P 0
    r = Empty: r = Application.Watches.Count: P r
    Application.Watches.Add "A2": P 0
    r = Empty: r = Application.Watches.Count: P r
    Application.Watches(1).Delete: P 0
    r = Empty: r = Application.Watches.Count: P r
    Application.Watches.Delete: P 0
    r = Empty: r = Application.Watches.Count: P r
    r = Empty: r = Application.Watches(1).Source: P r
    r = Empty: r = Application.ODBCErrors.Count: P r
    r = Empty: r = Application.OLEDBErrors.Count: P r
    r = Empty: r = Application.ODBCErrors(1).ErrorString: P r
    r = Empty: r = Application.ProtectedViewWindows.Count: P r
    r = Empty: r = Application.ActiveProtectedViewWindow Is Nothing: P r
    r = Empty: r = Application.UsedObjects.Count > 0: P r
    r = Empty: r = Application.AddIns("no such add-in").Name: P r
    r = Empty: r = Application.AddIns(0).Name: P r
    r = Empty: r = Application.AddIns(9999).Name: P r
    r = Empty: r = Application.COMAddIns("no.such").ProgID: P r
    r = Empty: r = Application.Dialogs(xlDialogOpen).Creator: P r
    r = Empty: r = Application.Dialogs(99999).Creator: P r
    r = Empty: r = Application.PreviousSelections(9).Address: P r
    r = Empty: r = Application.ClipboardFormats(1): P r
    r = Empty: r = Application.RegisteredFunctions: P r
    r = Empty: r = Application.FileConverters: P r
    r = Empty: r = Application.FileExportConverters.Count >= 0: P r
    r = Empty: r = Application.RTD.ThrottleInterval: P r
    r = Empty: r = Application.Speech.Direction: P r
    r = Empty: r = Application.Speech.SpeakCellOnEnter: P r
    r = Empty: r = Application.DefaultWebOptions.AllowPNG: P r
    r = Empty: r = Application.DefaultWebOptions.AlwaysSaveInDefaultEncoding: P r
    r = Empty: r = Application.DefaultWebOptions.CheckIfOfficeIsHTMLEditor: P r
    r = Empty: r = Application.DefaultWebOptions.DownloadComponents: P r
    r = Empty: r = Application.DefaultWebOptions.Encoding: P r
    r = Empty: r = Application.DefaultWebOptions.FolderSuffix: P r
    r = Empty: r = Application.DefaultWebOptions.LoadPictures: P r
    r = Empty: r = Application.DefaultWebOptions.LocationOfComponents: P r
    r = Empty: r = Application.DefaultWebOptions.OrganizeInFolder: P r
    r = Empty: r = Application.DefaultWebOptions.PixelsPerInch: P r
    r = Empty: r = Application.DefaultWebOptions.RelyOnCSS: P r
    r = Empty: r = Application.DefaultWebOptions.RelyOnVML: P r
    r = Empty: r = Application.DefaultWebOptions.SaveHiddenData: P r
    r = Empty: r = Application.DefaultWebOptions.SaveNewWebPagesAsWebArchives: P r
    r = Empty: r = Application.DefaultWebOptions.ScreenSize: P r
    r = Empty: r = Application.DefaultWebOptions.TargetBrowser: P r
    r = Empty: r = Application.DefaultWebOptions.UpdateLinksOnSave: P r
    r = Empty: r = Application.DefaultWebOptions.UseLongFileNames: P r
    r = Empty: r = Application.DefaultWebOptions.Fonts.Count: P r
    r = Empty: r = Application.DefaultWebOptions.Fonts(msoCharacterSetEnglishWesternEuropeanOtherLatinScript).ProportionalFont: P r
    r = Empty: r = Application.DefaultWebOptions.Fonts(msoCharacterSetEnglishWesternEuropeanOtherLatinScript).ProportionalFontSize: P r
    r = Empty: r = Application.DefaultWebOptions.Fonts(msoCharacterSetEnglishWesternEuropeanOtherLatinScript).FixedWidthFont: P r
    r = Empty: r = Application.DefaultWebOptions.Fonts(msoCharacterSetEnglishWesternEuropeanOtherLatinScript).FixedWidthFontSize: P r
    r = Empty: r = ThisWorkbook.WebOptions.AllowPNG: P r
    r = Empty: r = ThisWorkbook.WebOptions.DownloadComponents: P r
    r = Empty: r = ThisWorkbook.WebOptions.Encoding: P r
    r = Empty: r = ThisWorkbook.WebOptions.FolderSuffix: P r
    r = Empty: r = ThisWorkbook.WebOptions.OrganizeInFolder: P r
    r = Empty: r = ThisWorkbook.WebOptions.PixelsPerInch: P r
    r = Empty: r = ThisWorkbook.WebOptions.RelyOnCSS: P r
    r = Empty: r = ThisWorkbook.WebOptions.RelyOnVML: P r
    r = Empty: r = ThisWorkbook.WebOptions.ScreenSize: P r
    r = Empty: r = ThisWorkbook.WebOptions.TargetBrowser: P r
    r = Empty: r = ThisWorkbook.WebOptions.UseLongFileNames: P r
    ThisWorkbook.WebOptions.UseDefaultFolderSuffix: P 0
    r = Empty: r = ThisWorkbook.PublishObjects.Count: P r
    r = Empty: r = ThisWorkbook.PublishObjects(1).Title: P r
    r = Empty: r = ThisWorkbook.ServerViewableItems.Count: P r
    r = Empty: r = ThisWorkbook.XmlNamespaces.Count: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    r = Empty: r = ThisWorkbook.CustomViews("no").Name: P r
    Lists = Done()
End Function

Public Function FileDialogs() As String
    Dim r As Variant
    On Error Resume Next
    Dim d As FileDialog
    Set d = Application.FileDialog(msoFileDialogFilePicker)
    r = Empty: r = d.DialogType: P r
    r = Empty: r = d.AllowMultiSelect: P r
    r = Empty: r = d.ButtonName: P r
    r = Empty: r = d.FilterIndex: P r
    r = Empty: r = d.Filters.Count > 0: P r
    r = Empty: r = d.InitialView: P r
    r = Empty: r = d.SelectedItems.Count: P r
    r = Empty: r = d.SelectedItems(1): P r
    d.Filters.Clear: P 0
    r = Empty: r = d.Filters.Count: P r
    d.Filters.Add "Texts", "*.txt; *.csv": P 0
    r = Empty: r = d.Filters(1).Description & d.Filters(1).Extensions: P r
    d.Filters.Add "First", "*.a", 1: P 0
    r = Empty: r = d.Filters(1).Description & d.Filters.Count: P r
    d.Filters.Add "Wrong", "": P 0
    d.Filters.Add "Wrong", "txt": P 0
    r = Empty: r = d.Filters.Count: P r
    r = Empty: r = d.FilterIndex: P r
    d.FilterIndex = 2: P 0
    r = Empty: r = d.FilterIndex: P r
    d.FilterIndex = 99: P 0
    r = Empty: r = d.FilterIndex: P r
    d.Title = "Choose": P 0
    r = Empty: r = d.Title: P r
    d.InitialFileName = "C:\x\": P 0
    r = Empty: r = Len(d.InitialFileName) > 0: P r
    d.AllowMultiSelect = False: P 0
    r = Empty: r = d.AllowMultiSelect: P r
    d.Filters.Delete 1: P 0
    r = Empty: r = d.Filters.Count: P r
    r = Empty: r = Application.FileDialog(msoFileDialogFilePicker).Title: P r
    r = Empty: r = Application.FileDialog(msoFileDialogFolderPicker).DialogType: P r
    r = Empty: r = Application.FileDialog(msoFileDialogFolderPicker).Filters.Count: P r
    r = Empty: r = Application.FileDialog(msoFileDialogOpen).AllowMultiSelect: P r
    r = Empty: r = Application.FileDialog(msoFileDialogSaveAs).DialogType: P r
    r = Empty: r = Application.FileDialog(77).DialogType: P r
    Application.FileDialog(msoFileDialogFilePicker).Filters.Clear: P 0
    FileDialogs = Done()
End Function

Public Function Bars() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As CommandBar, c As CommandBarControl, i As Integer
    r = Empty: r = Application.CommandBars.Count > 50: P r
    r = Empty: r = Application.CommandBars("Cell").Name: P r
    r = Empty: r = Application.CommandBars("Cell").Type: P r
    r = Empty: r = Application.CommandBars("Cell").BuiltIn: P r
    r = Empty: r = Application.CommandBars("Worksheet Menu Bar").Index: P r
    r = Empty: r = Application.CommandBars("Standard").Name: P r
    r = Empty: r = Application.CommandBars("Formatting").Visible: P r
    r = Empty: r = Application.CommandBars("no such bar").Name: P r
    r = Empty: r = Application.CommandBars.ActiveMenuBar.Name: P r
    Set b = Application.CommandBars.Add("FreeSlate test", msoBarTop, False, True)
    r = Empty: r = b.Name: P r
    r = Empty: r = b.Visible: P r
    r = Empty: r = b.BuiltIn: P r
    r = Empty: r = b.Position: P r
    r = Empty: r = b.Controls.Count: P r
    r = Empty: r = b.Enabled: P r
    b.Visible = True: P 0
    r = Empty: r = b.Visible: P r
    Set c = b.Controls.Add(msoControlButton)
    r = Empty: r = TypeName(c): P r
    r = Empty: r = c.Type: P r
    r = Empty: r = c.Caption: P r
    c.Caption = "&Do it": P 0
    r = Empty: r = c.Caption: P r
    c.OnAction = "Module1.DoIt": P 0
    r = Empty: r = Right(c.OnAction, 12): P r
    c.FaceId = 59: P 0
    r = Empty: r = c.FaceId: P r
    r = Empty: r = c.Style: P r
    c.Style = msoButtonIconAndCaption: P 0
    r = Empty: r = c.Style: P r
    c.Tag = "own": P 0
    r = Empty: r = c.Tag: P r
    r = Empty: r = c.TooltipText: P r
    r = Empty: r = c.DescriptionText: P r
    c.TooltipText = "tip": P 0
    r = Empty: r = c.TooltipText: P r
    r = Empty: r = c.Enabled & c.Visible & c.BeginGroup & c.BuiltIn: P r
    c.BeginGroup = True: P 0
    r = Empty: r = c.BeginGroup: P r
    r = Empty: r = c.Id: P r
    r = Empty: r = c.Index: P r
    r = Empty: r = c.State: P r
    c.State = msoButtonDown: P 0
    r = Empty: r = c.State: P r
    r = Empty: r = c.Priority: P r
    r = Empty: r = c.Parameter: P r
    r = Empty: r = c.HelpContextId: P r
    r = Empty: r = c.OLEUsage: P r
    Set c = b.Controls.Add(msoControlComboBox)
    r = Empty: r = TypeName(c): P r
    c.AddItem "one": P 0
    c.AddItem "two": P 0
    c.AddItem "zero", 1: P 0
    r = Empty: r = c.ListCount: P r
    r = Empty: r = c.List(1): P r
    c.ListIndex = 2: P 0
    r = Empty: r = c.Text: P r
    r = Empty: r = c.ListIndex: P r
    c.RemoveItem 1: P 0
    r = Empty: r = c.ListCount: P r
    c.Clear: P 0
    r = Empty: r = c.ListCount: P r
    Set c = b.Controls.Add(msoControlPopup)
    r = Empty: r = TypeName(c): P r
    r = Empty: r = c.Controls.Count: P r
    r = Empty: r = TypeName(c.Controls.Add(msoControlButton)): P r
    r = Empty: r = c.Controls.Count: P r
    r = Empty: r = TypeName(c.CommandBar): P r
    Set c = b.Controls.Add(msoControlEdit, Before:=1)
    r = Empty: r = c.Index & TypeName(c): P r
    r = Empty: r = b.Controls.Count: P r
    r = Empty: r = b.Controls("Do it").Caption: P r
    r = Empty: r = b.Controls("&Do it").Caption: P r
    r = Empty: r = b.Controls(99).Caption: P r
    r = Empty: r = Application.CommandBars.FindControl(Tag:="own").Caption: P r
    r = Empty: r = b.FindControl(Tag:="own").Caption: P r
    r = Empty: r = b.FindControl(Tag:="none") Is Nothing: P r
    r = Empty: r = Application.CommandBars.FindControls(Tag:="own").Count: P r
    b.Controls(1).Delete: P 0
    r = Empty: r = b.Controls.Count: P r
    b.Name = "FreeSlate other": P 0
    r = Empty: r = b.Name: P r
    Application.CommandBars.Add "FreeSlate other": P 0
    b.Reset: P 0
    b.Delete: P 0
    r = Empty: r = Application.CommandBars("FreeSlate other").Name: P r
    r = Empty: r = Application.CommandBars.GetEnabledMso("Copy"): P r
    r = Empty: r = Application.CommandBars.GetPressedMso("Bold"): P r
    r = Empty: r = Application.CommandBars.GetLabelMso("Copy"): P r
    r = Empty: r = Application.CommandBars.GetVisibleMso("Copy"): P r
    r = Empty: r = Application.CommandBars.GetEnabledMso("NoSuchThing"): P r
    r = Empty: r = Application.CommandBars.AdaptiveMenus: P r
    r = Empty: r = Application.CommandBars.DisplayTooltips: P r
    r = Empty: r = Application.CommandBars.LargeButtons: P r
    r = Empty: r = Application.CommandBars.MenuAnimationStyle: P r
    Bars = Done()
End Function
