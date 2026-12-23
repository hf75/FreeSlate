' What macros find besides the objects of every day: menus of old, themes, XML parts, custom views, ranges users may edit, functions of old macro sheets.
'== Module1
Option Explicit

Public Function Whole(r As Range) As String
    Whole = r.Address(External:=False) & " " & r.Parent.Name
End Function

Public Function InDouble(x As Double) As Double
    InDouble = x * 2
End Function

Public Function Three(a, Optional b = 7, Optional c = 8) As String
    Three = a & "/" & b & "/" & c
End Function

Public Function Kinds(a) As String
    Kinds = TypeName(a)
End Function

Public Function PivotLayouts() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.InGridDropZones: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayFieldCaptions: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.FieldListSortAscending: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.ViewCalculatedMembers: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayContextTooltips: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.ShowDrillIndicators: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayEmptyColumn: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayEmptyRow: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayMemberPropertyTooltips: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.ShowValuesRow: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayNullString: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.NullString: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayErrorString: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.ErrorString: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.HasAutoFormat: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.PageFieldOrder: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.MergeLabels: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.PreserveFormatting: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.PageFieldWrapCount: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.CompactRowIndent: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.PrintDrillIndicators: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.RepeatItemsOnEachPrintedPage: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.PrintTitles: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.AllowMultipleFilters: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.CalculatedMembersInFilters: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.VisualTotalsForSets: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.VisualTotals: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.TotalsAnnotation: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.RowGrand: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.ColumnGrand: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.SubtotalHiddenPageItems: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.SortUsingCustomLists: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.SaveData: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.EnableDrilldown: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.RefreshOnFileOpen: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.xlMissingItemsNone: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.Subtotals: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.SubtotalLocation: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.LayoutBlankLine: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.RowAxisLayout: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.RepeatAllLabels: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.DisplayImmediateItems: P r
    r = Empty: r = Application.DefaultPivotTableLayoutOptions.EnableWriteback: P r
    PivotLayouts = Done()
End Function

Public Function OfOldVersions() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = TypeName(Application.FileSearch): P r
    r = Empty: r = TypeName(Application.FileFind): P r
    r = Empty: r = TypeName(Application.Assistant): P r
    r = Empty: r = TypeName(Application.AnswerWizard): P r
    r = Empty: r = TypeName(Application.SmartTagRecognizers): P r
    r = Empty: r = TypeName(Application.QuickAnalysis): P r
    r = Empty: r = TypeName(Application.NewWorkbook): P r
    r = Empty: r = TypeName(Application.LanguageSettings): P r
    r = Empty: r = TypeName(Application.UsedObjects): P r
    r = Empty: r = TypeName(Application.Speech): P r
    r = Empty: r = TypeName(Application.RTD): P r
    r = Empty: r = TypeName(Application.DataPrivacyOptions): P r
    r = Empty: r = TypeName(Application.SensitivityLabelPolicy): P r
    r = Empty: r = TypeName(Application.Dummy101): P r
    r = Empty: r = Application.Dummy22: P r
    r = Empty: r = Application.Dummy23: P r
    r = Empty: r = TypeName(Application.SmartArtLayouts): P r
    r = Empty: r = TypeName(Application.SmartArtColors): P r
    r = Empty: r = TypeName(Application.SmartArtQuickStyles): P r
    r = Empty: r = TypeName(Application.Assistance): P r
    r = Empty: r = Application.MailSystem: P r
    r = Empty: r = TypeName(Application.MailSession): P r
    r = Empty: r = Application.OrganizationName = "": P r
    r = Empty: r = Left(Application.ProductCode, 9): P r
    r = Empty: r = Application.OperatingSystem: P r
    r = Empty: r = Application.CanPlaySounds: P r
    r = Empty: r = TypeName(Application.VBE): P r
    r = Empty: r = TypeName(ThisWorkbook.VBProject): P r
    r = Empty: r = ThisWorkbook.HasVBProject: P r
    r = Empty: r = ThisWorkbook.VBASigned: P r
    r = Empty: r = Application.Assistant.Visible: P r
    r = Empty: r = Application.DDEAppReturnCode: P r
    r = Empty: r = Application.Hwnd > 0: P r
    r = Empty: r = Application.LanguageSettings.LanguageID(1): P r
    r = Empty: r = Application.LanguageSettings.LanguageID(2): P r
    r = Empty: r = Application.LanguageSettings.LanguageID(3): P r
    r = Empty: r = Application.LanguageSettings.LanguagePreferredForEditing(1031): P r
    r = Empty: r = Application.LanguageSettings.LanguagePreferredForEditing(1033): P r
    r = Empty: r = Application.LanguageSettings.LanguageID(9): P r
    r = Empty: r = Application.CommandBars.Count > 100: P r
    r = Empty: r = Application.FileConverters: P r
    r = Empty: r = Application.CalculationVersion > 190000: P r
    OfOldVersions = Done()
End Function

Public Function MenusOfOld() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Application.MenuBars.Count: P r
    r = Empty: r = Application.MenuBars(1).Caption: P r
    r = Empty: r = Application.MenuBars(xlWorksheet).Caption: P r
    r = Empty: r = Application.MenuBars(xlWorksheet).Menus.Count: P r
    r = Empty: r = Application.MenuBars(xlWorksheet).Menus(1).Caption: P r
    r = Empty: r = Application.MenuBars(xlWorksheet).Menus(1).MenuItems.Count: P r
    r = Empty: r = Application.MenuBars(xlWorksheet).BuiltIn: P r
    r = Empty: r = Application.ActiveMenuBar.Caption: P r
    r = Empty: r = Application.ActiveMenuBar.Index: P r
    r = Empty: r = Application.MenuBars("no such bar").Caption: P r
    r = Empty: r = Err.Number: P r
    r = Empty: r = Application.ShortcutMenus(xlWorksheetCell).Caption: P r
    r = Empty: r = Application.ShortcutMenus(xlWorksheetCell).MenuItems.Count > 5: P r
    r = Empty: r = Application.Toolbars.Count > 10: P r
    r = Empty: r = Application.Toolbars(1).Name: P r
    r = Empty: r = Application.Toolbars("Standard").Visible: P r
    r = Empty: r = Application.Toolbars("Standard").BuiltIn: P r
    r = Empty: r = Application.Toolbars("Standard").Position: P r
    r = Empty: r = Application.Toolbars("Standard").Protection: P r
    r = Empty: r = Application.Toolbars("Standard").ToolbarButtons.Count > 3: P r
    r = Empty: r = Application.Toolbars("no such bar").Name: P r
    MenusOfOld = Done()
End Function

Public Function MacroFunctions() As String
    Dim r As Variant
    On Error Resume Next
    Sheet1.Range("A1").Value = 5
    Sheet1.Range("A2").Value = "text"
    Sheet1.Activate
    Sheet1.Range("B2").Select
    r = Empty: r = ExecuteExcel4Macro("SUM(1,2)"): P r
    r = Empty: r = ExecuteExcel4Macro("R1C1"): P r
    r = Empty: r = ExecuteExcel4Macro("Sheet1!R1C1"): P r
    r = Empty: r = ExecuteExcel4Macro("Sheet1!A1"): P r
    r = Empty: r = ExecuteExcel4Macro("R1C1*2"): P r
    r = Empty: r = ExecuteExcel4Macro("=SUM(1,2)"): P r
    r = Empty: r = ExecuteExcel4Macro("SUM(R1C1:R2C1)"): P r
    r = Empty: r = TypeName(ExecuteExcel4Macro("R1C1:R2C1")): P r
    r = Empty: r = TypeName(ExecuteExcel4Macro("{1,2,3}")): P r
    r = Empty: r = ExecuteExcel4Macro("GET.WORKSPACE(2)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.WORKSPACE(1)") Like "Windows*": P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(3)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(7)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(10)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(12)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(76)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.DOCUMENT(88)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(5,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(63,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(38,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(6,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(7,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.CELL(48,Sheet1!R1C1)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.WORKBOOK(4)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.WORKBOOK(16)"): P r
    r = Empty: r = TypeName(ExecuteExcel4Macro("GET.WORKBOOK(1)")): P r
    r = Empty: r = ExecuteExcel4Macro("GET.WINDOW(2)"): P r
    r = Empty: r = ExecuteExcel4Macro("GET.TOOLBAR(7,""Ribbon"")"): P r
    r = Empty: r = ExecuteExcel4Macro("nothing"): P r
    r = Empty: r = ExecuteExcel4Macro("NOTHING(1)"): P r
    r = Empty: r = ExecuteExcel4Macro("SUM(1"): P r
    r = Empty: r = ExecuteExcel4Macro(""): P r
    r = Empty: r = ExecuteExcel4Macro("1/0"): P r
    r = Empty: r = ExecuteExcel4Macro("NA()"): P r
    r = Empty: r = ExecuteExcel4Macro("""a""&""b"""): P r
    r = Empty: r = ExecuteExcel4Macro("TRUE"): P r
    r = Empty: r = ExecuteExcel4Macro("SELECT(""R3C3"")"): P r
    r = Empty: r = ActiveCell.Address: P r
    r = Empty: r = ExecuteExcel4Macro("FORMULA(7,Sheet1!R5C5)"): P r
    r = Empty: r = Sheet1.Range("E5").Value: P r
    r = Empty: r = ExecuteExcel4Macro("ACTIVE.CELL()"): P r
    r = Empty: r = ExecuteExcel4Macro("REFTEXT(ACTIVE.CELL())"): P r
    r = Empty: r = ExecuteExcel4Macro("CALCULATE.NOW()"): P r
    r = Empty: r = ExecuteExcel4Macro("ECHO(FALSE)"): P r
    r = Empty: r = ExecuteExcel4Macro("ECHO(TRUE)"): P r
    r = Empty: r = ExecuteExcel4Macro("MESSAGE(TRUE,""Busy"")"): P r
    r = Empty: r = Application.StatusBar: P r
    r = Empty: r = ExecuteExcel4Macro("MESSAGE(FALSE)"): P r
    r = Empty: r = ExecuteExcel4Macro("DIRECTORY()") <> "": P r
    r = Empty: r = ExecuteExcel4Macro("EVALUATE(""1+2"")"): P r
    r = Empty: r = ExecuteExcel4Macro("CONVERT(1,""m"",""cm"")"): P r
    r = Empty: r = ExecuteExcel4Macro("InDouble(4)"): P r
    MacroFunctions = Done()
End Function

Public Function ThemeOfBook() As String
    Dim r As Variant
    On Error Resume Next
    Dim t As Object, i As Integer
    Set t = ThisWorkbook.Theme
    r = Empty: r = TypeName(t): P r
    r = Empty: r = TypeName(t.ThemeColorScheme): P r
    r = Empty: r = TypeName(t.ThemeColorScheme.Parent): P r
    r = Empty: r = TypeName(t.ThemeFontScheme): P r
    r = Empty: r = TypeName(t.ThemeEffectScheme): P r
    r = Empty: r = t.ThemeColorScheme.Count: P r
    For i = 1 To 12
    r = Empty: r = Hex(t.ThemeColorScheme.Colors(i).RGB) & " " & t.ThemeColorScheme.Colors(i).ThemeColorSchemeIndex: P r
    Next
    r = Empty: r = t.ThemeColorScheme.Colors(0).RGB: P r
    r = Empty: r = t.ThemeColorScheme.Colors(13).RGB: P r
    r = Empty: r = t.ThemeColorScheme.GetCustomColor("no such color"): P r
    t.ThemeColorScheme.Colors(5).RGB = 255: P 0
    r = Empty: r = t.ThemeColorScheme.Colors(5).RGB: P r
    Sheet1.Range("A1").Interior.ThemeColor = xlThemeColorAccent1
    r = Empty: r = Sheet1.Range("A1").Interior.Color: P r
    r = Empty: r = t.ThemeFontScheme.MajorFont.Count: P r
    r = Empty: r = t.ThemeFontScheme.MajorFont(1).Name <> "": P r
    r = Empty: r = t.ThemeFontScheme.MinorFont.Item(1).Name <> "": P r
    t.ThemeFontScheme.MinorFont(1).Name = "Arial": P 0
    r = Empty: r = t.ThemeFontScheme.MinorFont(1).Name: P r
    r = Empty: r = t.ThemeFontScheme.MinorFont(4).Name: P r
    r = Empty: r = TypeName(t.ThemeFontScheme.MinorFont(1)): P r
    r = Empty: r = TypeName(t.ThemeFontScheme.MinorFont): P r
    r = Empty: r = TypeName(t.ThemeColorScheme.Colors(1)): P r
    r = Empty: r = Sheet1.Range("C1").Font.Name: P r
    Sheet1.Range("A1").Clear
    ThemeOfBook = Done()
End Function

Public Function XmlParts() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As Object, n As Object, i As Integer
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    For i = 1 To 3
    r = Empty: r = ThisWorkbook.CustomXMLParts(i).NamespaceURI & " " & ThisWorkbook.CustomXMLParts(i).BuiltIn & " " & ThisWorkbook.CustomXMLParts(i).DocumentElement.BaseName: P r
    Next
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own""><one a=""1"">first</one><one>second</one><two/></own>")
    r = Empty: r = TypeName(x): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    r = Empty: r = x.BuiltIn: P r
    r = Empty: r = Len(x.Id): P r
    r = Empty: r = x.NamespaceURI: P r
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.BaseName: P r
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    r = Empty: r = x.DocumentElement.HasChildNodes: P r
    r = Empty: r = x.DocumentElement.NodeType: P r
    r = Empty: r = x.DocumentElement.NodeValue: P r
    r = Empty: r = x.DocumentElement.Text: P r
    r = Empty: r = x.DocumentElement.XPath: P r
    r = Empty: r = x.DocumentElement.XML: P r
    x.NamespaceManager.AddNamespace "o", "urn:own": P 0
    r = Empty: r = x.NamespaceManager.Count: P r
    r = Empty: r = x.NamespaceManager.LookupPrefix("urn:own"): P r
    r = Empty: r = x.NamespaceManager.LookupNamespace("o"): P r
    r = Empty: r = x.NamespaceManager.LookupPrefix("urn:none"): P r
    r = Empty: r = x.NamespaceManager(1).Prefix & "=" & x.NamespaceManager(1).NamespaceURI: P r
    r = Empty: r = x.SelectNodes("//o:one").Count: P r
    r = Empty: r = x.SelectSingleNode("/o:own/o:one[2]").Text: P r
    r = Empty: r = x.SelectSingleNode("//o:one/@a").Text: P r
    r = Empty: r = x.SelectSingleNode("//o:one/@a").NodeType: P r
    r = Empty: r = x.SelectSingleNode("//o:none") Is Nothing: P r
    r = Empty: r = x.SelectNodes("//[").Count: P r
    Set n = x.SelectSingleNode("//o:one[1]")
    r = Empty: r = n.Attributes.Count: P r
    r = Empty: r = n.Attributes(1).BaseName & n.Attributes(1).NodeValue: P r
    r = Empty: r = n.FirstChild.NodeType: P r
    r = Empty: r = n.FirstChild.NodeValue: P r
    r = Empty: r = n.NextSibling.Text: P r
    r = Empty: r = n.PreviousSibling Is Nothing: P r
    r = Empty: r = n.ParentNode.BaseName: P r
    n.Text = "changed": P 0
    r = Empty: r = x.SelectSingleNode("//o:one[1]").XML: P r
    x.AddNode x.DocumentElement, "three", "urn:own", Nothing, msoCustomXMLNodeElement, "new": P 0
    r = Empty: r = x.DocumentElement.XML: P r
    x.DocumentElement.AppendChildNode "four", "urn:own", msoCustomXMLNodeElement, "last": P 0
    r = Empty: r = x.DocumentElement.LastChild.XML: P r
    x.DocumentElement.AppendChildNode "at", "", msoCustomXMLNodeAttribute, "7": P 0
    r = Empty: r = x.DocumentElement.Attributes.Count: P r
    n.Delete: P 0
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    x.DocumentElement.InsertSubtreeBefore "<x xmlns=""urn:own""/>", x.DocumentElement.FirstChild: P 0
    r = Empty: r = x.XML: P r
    x.DocumentElement.ReplaceChildNode x.DocumentElement.FirstChild, "y", "urn:own", msoCustomXMLNodeElement, "z": P 0
    r = Empty: r = x.DocumentElement.FirstChild.XML: P r
    x.DocumentElement.RemoveChild x.DocumentElement.FirstChild: P 0
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    r = Empty: r = x.Errors.Count: P r
    r = Empty: r = x.LoadXML("<a>"): P r
    r = Empty: r = x.LoadXML("<a/>"): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.SelectByNamespace("urn:own").Count: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.SelectByID(x.Id) Is Nothing: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.SelectByID("none") Is Nothing: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts("urn:own").XML: P r
    x.Delete: P 0
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    r = Empty: r = x.XML: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(9).XML: P r
    r = Empty: r = TypeName(ThisWorkbook.CustomXMLParts.Add): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(ThisWorkbook.CustomXMLParts.Count).XML: P r
    ThisWorkbook.CustomXMLParts(1).Delete: P 0
    ThisWorkbook.CustomXMLParts(ThisWorkbook.CustomXMLParts.Count).Delete: P 0
    XmlParts = Done()
End Function

Public Function ViewsOfUsers() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Object
    Sheet1.Activate
    Sheet1.Range("C3").Select
    Set v = ThisWorkbook.CustomViews.Add("one", True, True)
    r = Empty: r = TypeName(v): P r
    r = Empty: r = v.Name: P r
    r = Empty: r = v.PrintSettings: P r
    r = Empty: r = v.RowColSettings: P r
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    Sheet1.Range("A1").Select
    Sheet1.Rows(5).Hidden = True
    ActiveWindow.Zoom = 150
    v.Show: P 0
    r = Empty: r = ActiveCell.Address: P r
    r = Empty: r = Sheet1.Rows(5).Hidden: P r
    r = Empty: r = ActiveWindow.Zoom: P r
    r = Empty: r = ThisWorkbook.CustomViews.Add("one").PrintSettings: P r
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    r = Empty: r = ThisWorkbook.CustomViews("ONE").Name: P r
    r = Empty: r = ThisWorkbook.CustomViews.Add("two", False, False).RowColSettings: P r
    r = Empty: r = ThisWorkbook.CustomViews(1).Name & ThisWorkbook.CustomViews(2).Name: P r
    r = Empty: r = ThisWorkbook.CustomViews(3).Name: P r
    r = Empty: r = ThisWorkbook.CustomViews.Add("").Name: P r
    ThisWorkbook.CustomViews("one").Delete: P 0
    ThisWorkbook.CustomViews(1).Delete: P 0
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    Sheet1.Rows(5).Hidden = False
    ActiveWindow.Zoom = 100
    ViewsOfUsers = Done()
End Function

Public Function RangesForUsers() As String
    Dim r As Variant
    On Error Resume Next
    Dim e As Object
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Count: P r
    Set e = Sheet1.Protection.AllowEditRanges.Add("Input", Sheet1.Range("B2:C3"), "pw")
    r = Empty: r = TypeName(e): P r
    r = Empty: r = e.Title: P r
    r = Empty: r = e.Range.Address: P r
    r = Empty: r = e.Users.Count: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Count: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Add("Input", Sheet1.Range("E2")).Title: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Add("Free", Sheet1.Range("E2")).Title: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Add("not a name", Sheet1.Range("E3")).Title: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Add("", Sheet1.Range("E3")).Title: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges(1).Title: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges("Free").Range.Address: P r
    r = Empty: r = Sheet1.Protection.AllowEditRanges(9).Title: P r
    e.Title = "Entry": P 0
    r = Empty: r = e.Title: P r
    Set e.Range = Sheet1.Range("B2:B9")
    r = Empty: r = Err.Number: P r
    r = Empty: r = e.Range.Address: P r
    e.ChangePassword "other": P 0
    Sheet1.Protect "sheet": P 0
    r = Empty: r = Sheet1.Range("E2").AllowEdit: P r
    r = Empty: r = Sheet1.Range("B2").AllowEdit: P r
    r = Empty: r = Sheet1.Range("A1").AllowEdit: P r
    Sheet1.Range("E2").Value = 1: P 0
    Sheet1.Range("B2").Value = 1: P 0
    e.Unprotect "wrong": P 0
    r = Empty: r = Sheet1.Range("B2").AllowEdit: P r
    e.Unprotect "other": P 0
    r = Empty: r = Sheet1.Range("B2").AllowEdit: P r
    Sheet1.Range("B2").Value = 1: P 0
    Sheet1.Range("A1").Value = 1: P 0
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Add("Late", Sheet1.Range("G1")).Title: P r
    e.Delete: P 0
    Sheet1.Unprotect "sheet": P 0
    e.Delete: P 0
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Count: P r
    Sheet1.Protection.AllowEditRanges(1).Delete: P 0
    Sheet1.Cells.Clear
    RangesForUsers = Done()
End Function

Public Function PublishedPlaces() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As Object
    Set x = ThisWorkbook.PublishObjects.Add(xlSourceRange, "C:\x\page.htm", "Sheet1", "$A$1:$B$2", xlHtmlStatic, "own_1", "Title")
    r = Empty: r = TypeName(x): P r
    r = Empty: r = x.Filename: P r
    r = Empty: r = x.Sheet: P r
    r = Empty: r = x.Source: P r
    r = Empty: r = x.SourceType: P r
    r = Empty: r = x.HtmlType: P r
    r = Empty: r = x.DivID: P r
    r = Empty: r = x.Title: P r
    r = Empty: r = x.AutoRepublish: P r
    r = Empty: r = ThisWorkbook.PublishObjects.Count: P r
    r = Empty: r = ThisWorkbook.PublishObjects(1).DivID: P r
    r = Empty: r = ThisWorkbook.PublishObjects("own_1").Title: P r
    x.Title = "Other": P 0
    r = Empty: r = x.Title: P r
    x.HtmlType = 5: P 0
    x.AutoRepublish = True: P 0
    r = Empty: r = x.AutoRepublish: P r
    x.Delete: P 0
    r = Empty: r = ThisWorkbook.PublishObjects.Count: P r
    PublishedPlaces = Done()
End Function

Public Function PartsOfBook() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As Object
    Set b = ThisWorkbook
    r = Empty: r = b.DocumentInspectors.Count: P r
    r = Empty: r = b.DocumentInspectors(1).Name: P r
    r = Empty: r = TypeName(b.DocumentInspectors(1)): P r
    r = Empty: r = b.Signatures.Count: P r
    r = Empty: r = TypeName(b.Signatures): P r
    r = Empty: r = TypeName(b.Research): P r
    r = Empty: r = TypeName(b.Sync): P r
    r = Empty: r = TypeName(b.SharedWorkspace): P r
    r = Empty: r = TypeName(b.SmartDocument): P r
    r = Empty: r = TypeName(b.ContentTypeProperties): P r
    r = Empty: r = TypeName(b.DocumentLibraryVersions): P r
    r = Empty: r = TypeName(b.ServerPolicy): P r
    r = Empty: r = TypeName(b.HTMLProject): P r
    r = Empty: r = TypeName(b.Container): P r
    r = Empty: r = TypeName(b.Mailer): P r
    r = Empty: r = TypeName(b.RoutingSlip): P r
    r = Empty: r = b.HasRoutingSlip: P r
    r = Empty: r = b.Routed: P r
    r = Empty: r = TypeName(b.Toolbars): P r
    r = Empty: r = TypeName(b.CommandBars): P r
    r = Empty: r = TypeName(b.SmartTagOptions): P r
    r = Empty: r = TypeName(b.IconSets): P r
    r = Empty: r = b.IconSets.Count: P r
    r = Empty: r = TypeName(b.SensitivityLabel): P r
    r = Empty: r = b.HasMailer: P r
    r = Empty: r = b.WorkIdentity: P r
    r = Empty: r = b.CalculationVersion: P r
    r = Empty: r = b.EncryptionProvider: P r
    r = Empty: r = b.ActiveSlicer Is Nothing: P r
    r = Empty: r = b.AutoSaveOn: P r
    r = Empty: r = b.PublishObjects.Count: P r
    r = Empty: r = TypeName(b.DefaultTableStyle): P r
    r = Empty: r = b.DefaultTableStyle: P r
    r = Empty: r = b.DefaultPivotTableStyle: P r
    r = Empty: r = b.DefaultSlicerStyle: P r
    r = Empty: r = b.DefaultTimelineStyle: P r
    r = Empty: r = b.TableStyles.Count: P r
    r = Empty: r = b.Styles.Count: P r
    PartsOfBook = Done()
End Function

Public Function OldSheets() As String
    Dim r As Variant
    On Error Resume Next
    Application.DisplayAlerts = False
    r = Empty: r = ThisWorkbook.DialogSheets.Count: P r
    r = Empty: r = TypeName(ThisWorkbook.DialogSheets.Add): P r
    r = Empty: r = ActiveSheet.Name: P r
    r = Empty: r = ActiveSheet.Type: P r
    r = Empty: r = TypeName(ActiveSheet.DialogFrame): P r
    r = Empty: r = ActiveSheet.DialogFrame.Caption: P r
    r = Empty: r = ActiveSheet.Buttons.Count: P r
    ActiveSheet.Delete: P 0
    r = Empty: r = ThisWorkbook.Modules.Count: P r
    r = Empty: r = TypeName(ThisWorkbook.Modules.Add): P r
    r = Empty: r = ThisWorkbook.Excel4MacroSheets.Count: P r
    r = Empty: r = TypeName(ThisWorkbook.Excel4MacroSheets.Add): P r
    r = Empty: r = ActiveSheet.Name: P r
    r = Empty: r = ActiveSheet.Type: P r
    r = Empty: r = ThisWorkbook.Excel4MacroSheets.Count: P r
    ActiveSheet.Range("A1").Formula = "=ALERT(""x"")"
    r = Empty: r = Err.Number: P r
    r = Empty: r = ActiveSheet.Range("A1").Formula: P r
    ActiveSheet.Range("A2").Formula = "=RETURN(5)"
    r = Empty: r = ActiveSheet.Range("A2").Formula: P r
    ActiveSheet.Delete: P 0
    r = Empty: r = ThisWorkbook.Sheets.Count: P r
    OldSheets = Done()
End Function

Public Function ArgumentsInFormulas() As String
    Dim r As Variant
    On Error Resume Next
    Dim n As Worksheet
    Application.DisplayAlerts = False
    Set n = Worksheets.Add(After:=Sheet1)
    n.Name = "Next"
    n.Range("A1").Value = 3
    Sheet1.Range("A1").Value = 4
    Sheet1.Range("C1").Formula = "=Kinds(Sheet1:Next!A1)"
    r = Empty: r = Sheet1.Range("C1").Text: P r
    Sheet1.Range("C2").Formula = "=InDouble({5})"
    r = Empty: r = Sheet1.Range("C2").Value: P r
    Sheet1.Range("C3").Formula = "=Three(1,,3)"
    r = Empty: r = Sheet1.Range("C3").Value: P r
    Sheet1.Range("C4").Formula = "=Three(,2)"
    r = Empty: r = Sheet1.Range("C4").Value: P r
    Sheet1.Range("C5").Formula = "=Kinds(Next!A1:B2)"
    r = Empty: r = Sheet1.Range("C5").Value: P r
    Sheet1.Range("C6").Formula = "=Whole(Next!A1:B2)"
    r = Empty: r = Sheet1.Range("C6").Value: P r
    Sheet1.Range("C7").Formula = "=InDouble(Next!A1)"
    r = Empty: r = Sheet1.Range("C7").Value: P r
    Sheet1.Range("C8").Formula2 = "=InDouble({1,2,3})"
    r = Empty: r = Sheet1.Range("C8").Text: P r
    Sheet1.Range("C9").Formula = "=SUM(InDouble(1),InDouble(2))"
    r = Empty: r = Sheet1.Range("C9").Value: P r
    n.Range("A1").Value = 8
    r = Empty: r = Sheet1.Range("C7").Value: P r
    n.Delete
    r = Empty: r = Sheet1.Range("C7").Formula: P r
    r = Empty: r = Sheet1.Range("C7").Text: P r
    r = Empty: r = Sheet1.Range("C6").Formula: P r
    Sheet1.Cells.Clear
    ArgumentsInFormulas = Done()
End Function

Public Function SettingsOfBooks() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, x As Workbook
    r = Empty: r = Application.Caption: P r
    Set w = Workbooks.Add
    r = Empty: r = Application.Caption Like "* - Excel": P r
    r = Empty: r = w.Saved: P r
    Application.Iteration = True: P 0
    r = Empty: r = w.Saved: P r
    r = Empty: r = ThisWorkbook.Saved: P r
    Application.Iteration = False: P 0
    Application.Calculation = xlCalculationManual: P 0
    r = Empty: r = w.Saved: P r
    Set x = Workbooks.Add
    r = Empty: r = Application.Calculation: P r
    Application.Calculation = xlCalculationAutomatic: P 0
    r = Empty: r = w.Saved: P r
    x.Close False
    Set x = Workbooks.Add
    r = Empty: r = x.Sheets.Count: P r
    x.Close False
    Sheet1.Range("A1").Value = 1234.5
    Sheet1.Range("A1").NumberFormat = "#,##0.00"
    r = Empty: r = Sheet1.Range("A1").Text: P r
    r = Empty: r = Sheet1.Range("A1").FormulaLocal: P r
    r = Empty: r = Sheet1.Range("A1").Text: P r
    Sheet1.Range("A1").Clear
    w.Close False
    SettingsOfBooks = Done()
End Function
